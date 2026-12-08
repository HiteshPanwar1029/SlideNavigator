using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace SlideNavigatorBridge
{
    public class BridgeServer
    {
        private const string PREFIX = "http://localhost:5001/";
        private const string ZOOM_NAME_PREFIX = "ZoomSlide_";

        private readonly PowerPoint.Application _app;
        private HttpListener _listener;
        private bool _running;

        // ── Zoom map ─────────────────────────────────────────────────────────
        //
        // One entry per (original slide, target shape) pair.
        //
        // Key   = "{originalSlideIndex}:{shapeName}"   e.g. "13:Picture 5"
        // Value = ZoomEntry carrying the zoom slide index and grid zone.
        //
        // Slide name format (persists to OOXML across save/restart):
        //   "ZoomSlide_{origIdx}_{zone}_{safeShapeName}"
        //   e.g. "ZoomSlide_13_middle-left_Picture_5"
        //
        // safeShapeName = shapeName.Replace(' ', '_')
        // On rebuild:   shapeName = safeShapeName.Replace('_', ' ')
        // (Shape names auto-assigned by PowerPoint are "Picture N", "Chart N"
        //  — never contain underscores — so round-trip is lossless in practice.)

        private class ZoomEntry
        {
            public int OriginalSlideIndex;
            public int ZoomSlideIndex;
            public string Zone;        // e.g. "middle-left"
            public string ShapeName;   // original shape name with spaces
        }

        private readonly Dictionary<string, ZoomEntry> _zoomMap =
            new Dictionary<string, ZoomEntry>();

        private static string MapKey(int origIdx, string shapeName) =>
            $"{origIdx}:{shapeName}";

        private static string SlideName(int origIdx, string zone, string shapeName) =>
            $"{ZOOM_NAME_PREFIX}{origIdx}_{zone}_{shapeName.Replace(' ', '_')}";

        public BridgeServer(PowerPoint.Application app) { _app = app; }

        // ── Start / Stop ─────────────────────────────────────────────────────
        public void Start()
        {
            _listener = new HttpListener();
            _listener.Prefixes.Add(PREFIX);
            _listener.Start();
            _running = true;
            Logger.Log($"Bridge listening on {PREFIX}");

            while (_running)
            {
                try
                {
                    var ctx = _listener.GetContext();
                    ThreadPool.QueueUserWorkItem(_ => HandleRequest(ctx));
                }
                catch (HttpListenerException) { break; }
                catch (Exception ex) { Logger.Log($"Loop error: {ex.Message}"); }
            }
        }

        public void Stop()
        {
            _running = false;
            _listener?.Stop();
            _listener?.Close();
        }

        // ── Router ───────────────────────────────────────────────────────────
        private void HandleRequest(HttpListenerContext context)
        {
            var req = context.Request;
            var resp = context.Response;

            resp.AddHeader("Access-Control-Allow-Origin", "*");
            resp.AddHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
            resp.AddHeader("Access-Control-Allow-Headers", "Content-Type");

            if (req.HttpMethod == "OPTIONS") { resp.StatusCode = 200; resp.Close(); return; }

            try
            {
                string body = "";
                if (req.HttpMethod == "POST" && req.ContentLength64 > 0)
                    using (var r = new StreamReader(req.InputStream, req.ContentEncoding))
                        body = r.ReadToEnd();

                string responseBody;
                switch (req.Url.AbsolutePath)
                {
                    case "/ping": responseBody = Json(new { ok = true, message = "SlideNavigator Bridge" }); break;
                    case "/goto": responseBody = HandleGoto(body); break;
                    case "/next": responseBody = HandleStep("next"); break;
                    case "/prev": responseBody = HandleStep("prev"); break;
                    case "/zoom": responseBody = HandleZoom(body); break;
                    case "/prepare-zoom": responseBody = HandlePrepareZoom(); break;
                    case "/cleanup-zoom": responseBody = HandleCleanupZoom(); break;
                    case "/status": responseBody = HandleStatus(); break;
                    default:
                        resp.StatusCode = 404;
                        responseBody = Json(new { error = "Not found" });
                        break;
                }

                byte[] buf = Encoding.UTF8.GetBytes(responseBody);
                resp.ContentType = "application/json";
                resp.ContentEncoding = Encoding.UTF8;
                resp.ContentLength64 = buf.Length;
                resp.OutputStream.Write(buf, 0, buf.Length);
            }
            catch (Exception ex)
            {
                Logger.Log($"Request error [{req.Url.AbsolutePath}]: {ex.Message}");
                resp.StatusCode = 500;
                byte[] err = Encoding.UTF8.GetBytes(Json(new { error = ex.Message }));
                resp.OutputStream.Write(err, 0, err.Length);
            }
            finally { resp.Close(); }
        }

        // ── POST /prepare-zoom ───────────────────────────────────────────────
        //
        // Creates one hidden zoom duplicate slide per qualifying shape per slide.
        // A slide with two images gets two zoom slides; a slide with one image
        // gets one zoom slide; a slide with no qualifying content gets none.
        //
        // Pass 1 — scan all slides and collect (slideIndex, shape) candidates.
        //           No modifications so indices stay stable during the scan.
        // Pass 2 — for each candidate: Duplicate() → MoveTo(end) → hide →
        //           strip animations → push non-target shapes off-canvas →
        //           resize target to fill slide → set fade transition.
        private string HandlePrepareZoom()
        {
            return RunOnSTA(() =>
            {
                var prs = _app.ActivePresentation
                    ?? throw new Exception("No active presentation");

                RemoveZoomSlides(prs);
                _zoomMap.Clear();

                float slideW = prs.PageSetup.SlideWidth;
                float slideH = prs.PageSetup.SlideHeight;

                // Pass 1 ──────────────────────────────────────────────────────
                int originalCount = prs.Slides.Count;
                var candidates = new List<Tuple<int, string, string>>(); // origIdx, shapeName, zone

                for (int i = 1; i <= originalCount; i++)
                {
                    var targets = FindAllZoomTargets(prs.Slides[i], slideW, slideH);
                    foreach (var shape in targets)
                    {
                        string zone = GetZone(shape, slideW, slideH);
                        candidates.Add(Tuple.Create(i, shape.Name, zone));
                    }
                }

                Logger.Log($"prepare-zoom: {candidates.Count} target shapes across {originalCount} slides");

                // Pass 2 ──────────────────────────────────────────────────────
                foreach (var candidate in candidates)
                {
                    int origIdx = candidate.Item1;
                    string shapeName = candidate.Item2;
                    string zone = candidate.Item3;
                    try
                    {
                        var originalSlide = prs.Slides[origIdx];

                        // Duplicate() — no clipboard, no timing races.
                        var dupeRange = originalSlide.Duplicate();
                        var zoomSlide = dupeRange[1];
                        zoomSlide.MoveTo(prs.Slides.Count);   // append to end
                        int zoomIdx = zoomSlide.SlideIndex;

                        // Persist origIdx + zone + shapeName into the slide name.
                        // This survives save/reload and lets RebuildZoomMap recover
                        // the full map without a fresh prepare-zoom call.
                        zoomSlide.Name = SlideName(origIdx, zone, shapeName);

                        // Hide before any shape work.
                        zoomSlide.SlideShowTransition.Hidden =
                            Microsoft.Office.Core.MsoTriState.msoTrue;

                        // Strip all entrance / exit / motion animations.
                        // Duplicate() copies the original <p:timing> XML verbatim.
                        // Without stripping, click-triggered entrance effects keep
                        // the target shape invisible until the user presses Space.
                        try
                        {
                            var tl = zoomSlide.TimeLine;
                            while (tl.MainSequence.Count > 0)
                                tl.MainSequence[1].Delete();

                            for (int s = tl.InteractiveSequences.Count; s >= 1; s--)
                            {
                                var seq = tl.InteractiveSequences[s];
                                while (seq.Count > 0)
                                    seq[1].Delete();
                            }
                        }
                        catch (Exception ex)
                        {
                            Logger.Log($"  [{origIdx}:{shapeName}] anim strip: {ex.Message}");
                        }

                        // Find the target shape by name on the copy.
                        PowerPoint.Shape zoomTarget = null;
                        foreach (PowerPoint.Shape s in zoomSlide.Shapes)
                        {
                            if (s.Name == shapeName) { zoomTarget = s; break; }
                        }
                        if (zoomTarget == null)
                        {
                            // Fallback: re-run detection (handles rare name-collision edge cases)
                            var fallback = FindAllZoomTargets(zoomSlide, slideW, slideH);
                            zoomTarget = fallback.FirstOrDefault();
                        }
                        if (zoomTarget == null)
                        {
                            zoomSlide.Delete();
                            Logger.Log($"  [{origIdx}:{shapeName}] target not found on copy — deleted");
                            continue;
                        }

                        // Push every non-target shape off-canvas.
                        // Never Delete() — placeholder shapes throw COMException on
                        // Delete() and corrupt the COM shapes iterator.
                        foreach (PowerPoint.Shape s in zoomSlide.Shapes)
                        {
                            if (s.Name == zoomTarget.Name) continue;
                            try { s.Left = -10000f; s.Top = -10000f; }
                            catch { }
                        }

                        // Resize target to fill slide.
                        float origW = zoomTarget.Width;
                        float origH = zoomTarget.Height;
                        float scale = Math.Min(slideW / origW, slideH / origH);

                        if (scale <= 1.01f)
                        {
                            Logger.Log($"  [{origIdx}:{shapeName}] already fills slide — skipped");
                            zoomSlide.Delete();
                            continue;
                        }

                        try { zoomTarget.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoFalse; }
                        catch { }

                        zoomTarget.Width = origW * scale;
                        zoomTarget.Height = origH * scale;

                        float actualW = zoomTarget.Width;
                        float actualH = zoomTarget.Height;
                        zoomTarget.Left = (slideW - actualW) / 2f;
                        zoomTarget.Top = (slideH - actualH) / 2f;

                        Logger.Log($"  [{origIdx}:{shapeName}] zone={zone}  " +
                                   $"{origW:F0}x{origH:F0} → {actualW:F0}x{actualH:F0}  " +
                                   $"scale={scale:F3}  zoomIdx={zoomIdx}");

                        // Fade transition — reliable via COM, no XML injection needed.
                        zoomSlide.SlideShowTransition.EntryEffect =
                            PowerPoint.PpEntryEffect.ppEffectFade;
                        zoomSlide.SlideShowTransition.Duration = 0.3f;

                        _zoomMap[MapKey(origIdx, shapeName)] =
                            new ZoomEntry
                            {
                                OriginalSlideIndex = origIdx,
                                ZoomSlideIndex = zoomIdx,
                                Zone = zone,
                                ShapeName = shapeName,
                            };
                    }
                    catch (Exception ex)
                    {
                        Logger.Log($"  [{origIdx}:{shapeName}] FAILED — {ex.Message}");
                    }
                }

                Logger.Log($"prepare-zoom done: {_zoomMap.Count} zoom slides created");
            });
        }

        // ── POST /cleanup-zoom ───────────────────────────────────────────────
        private string HandleCleanupZoom()
        {
            return RunOnSTA(() =>
            {
                var prs = _app.ActivePresentation;
                if (prs != null) RemoveZoomSlides(prs);
                _zoomMap.Clear();
            });
        }

        // Removes all zoom slides: named "ZoomSlide_*" (our scheme) AND any
        // hidden slide (catches ghost copies from old sessions).
        // Deletes in reverse index order so earlier indices stay stable.
        private static void RemoveZoomSlides(PowerPoint.Presentation prs)
        {
            var toDelete = new List<PowerPoint.Slide>();
            foreach (PowerPoint.Slide slide in prs.Slides)
            {
                try
                {
                    bool isNamed = slide.Name.StartsWith(ZOOM_NAME_PREFIX);
                    bool isHidden = slide.SlideShowTransition.Hidden ==
                                    Microsoft.Office.Core.MsoTriState.msoTrue;
                    if (isNamed || isHidden) toDelete.Add(slide);
                }
                catch { }
            }
            for (int i = toDelete.Count - 1; i >= 0; i--)
                try { toDelete[i].Delete(); } catch { }

            if (toDelete.Count > 0)
                Logger.Log($"RemoveZoomSlides: deleted {toDelete.Count} slide(s)");
        }

        // Rebuilds _zoomMap from slide Names when the bridge restarts but zoom
        // slides are still in the deck.
        // Parses "ZoomSlide_{origIdx}_{zone}_{safeShapeName}" into a ZoomEntry.
        private void RebuildZoomMapFromSlideNames(PowerPoint.Presentation prs)
        {
            _zoomMap.Clear();
            foreach (PowerPoint.Slide slide in prs.Slides)
            {
                try
                {
                    string name = slide.Name;
                    if (!name.StartsWith(ZOOM_NAME_PREFIX)) continue;

                    // Strip prefix then split into exactly 3 parts on the first
                    // three underscores: [origIdx] [zone] [safeShapeName...]
                    // "13_middle-left_Picture_5" → ["13","middle-left","Picture_5"]
                    string rest = name.Substring(ZOOM_NAME_PREFIX.Length);
                    var parts = rest.Split(new char[] { '_' }, 3);
                    if (parts.Length < 3) continue;

                    if (!int.TryParse(parts[0], out int origIdx)) continue;
                    string zone = parts[1];
                    string shapeName = parts[2].Replace('_', ' ');
                    string key = MapKey(origIdx, shapeName);

                    _zoomMap[key] = new ZoomEntry
                    {
                        OriginalSlideIndex = origIdx,
                        ZoomSlideIndex = slide.SlideIndex,
                        Zone = zone,
                        ShapeName = shapeName,
                    };
                }
                catch { }
            }
            if (_zoomMap.Count > 0)
                Logger.Log($"RebuildZoomMap: recovered {_zoomMap.Count} entry/entries from slide names");
        }

        // ── POST /zoom ───────────────────────────────────────────────────────
        //
        // Request body: { "direction": "in"|"out", "zone": "<zone-string>|null" }
        //
        // zone is optional.  When provided it selects which image on the current
        // slide to zoom into.  When absent and the slide has exactly one zoom
        // target, that target is used.  When absent and multiple targets exist,
        // the first one in the map is used (and a warning is logged).
        //
        // GotoSlide uses msoFalse (navigate by INDEX, not slide number).
        private string HandleZoom(string body)
        {
            var data = new JavaScriptSerializer().Deserialize<ZoomRequest>(body);
            if (data == null) return Json(new { ok = false, error = "Invalid body" });

            return RunOnSTA(() =>
            {
                if (_app.SlideShowWindows.Count == 0)
                {
                    Logger.Log("Zoom: no slideshow running");
                    return;
                }

                var prs = _app.ActivePresentation;
                if (prs == null) return;

                if (_zoomMap.Count == 0)
                    RebuildZoomMapFromSlideNames(prs);

                var view = _app.SlideShowWindows[1].View;
                int current = view.CurrentShowPosition;

                if (data.direction == "out")
                {
                    // Reverse-lookup: find the original that owns current zoom slide
                    var entry = _zoomMap.Values
                        .FirstOrDefault(e => e.ZoomSlideIndex == current);

                    if (entry != null)
                    {
                        view.GotoSlide(entry.OriginalSlideIndex,
                                       Microsoft.Office.Core.MsoTriState.msoFalse);
                        Logger.Log($"Zoom out: {current} → original slide {entry.OriginalSlideIndex}");
                    }
                    else
                    {
                        Logger.Log($"Zoom out: slide {current} is not a zoom slide — ignored");
                    }
                }
                else // "in"
                {
                    // Collect all zoom entries that belong to the current slide
                    var candidates = _zoomMap.Values
                        .Where(e => e.OriginalSlideIndex == current)
                        .ToList();

                    if (candidates.Count == 0)
                    {
                        Logger.Log($"Zoom in: no zoom target for slide {current}");
                        return;
                    }

                    ZoomEntry target;

                    if (!string.IsNullOrWhiteSpace(data.zone))
                    {
                        // Zone specified — find the entry whose zone matches
                        target = candidates.FirstOrDefault(e => e.Zone == data.zone);

                        if (target == null)
                        {
                            // Log available zones to help debug mis-transcriptions
                            string available = string.Join(", ", candidates.Select(e => $"{e.Zone}({e.ShapeName})"));
                            Logger.Log($"Zoom in: zone '{data.zone}' not found on slide {current}. " +
                                       $"Available: {available}");
                            return;
                        }
                    }
                    else if (candidates.Count == 1)
                    {
                        target = candidates[0];
                    }
                    else
                    {
                        // Multiple targets, no zone — use first but warn
                        target = candidates[0];
                        string available = string.Join(", ", candidates.Select(e => e.Zone));
                        Logger.Log($"Zoom in: no zone specified for multi-image slide {current} " +
                                   $"({candidates.Count} targets: {available}). Using first.");
                    }

                    view.GotoSlide(target.ZoomSlideIndex,
                                   Microsoft.Office.Core.MsoTriState.msoFalse);
                    Logger.Log($"Zoom in: slide {current} + zone '{target.Zone}' " +
                               $"→ zoom slide {target.ZoomSlideIndex} ('{target.ShapeName}')");
                }
            });
        }

        // ── POST /goto ───────────────────────────────────────────────────────
        private string HandleGoto(string body)
        {
            var data = new JavaScriptSerializer().Deserialize<GotoRequest>(body);
            if (data == null || data.slideIndex < 1)
                return Json(new { ok = false, error = "Invalid slideIndex" });

            return RunOnSTA(() =>
            {
                if (_app.SlideShowWindows.Count > 0)
                {
                    var view = _app.SlideShowWindows[1].View;
                    view.GotoSlide(data.slideIndex, Microsoft.Office.Core.MsoTriState.msoFalse);
                    SkipAllAnimations(view);
                }
                else
                {
                    int total = _app.ActivePresentation?.Slides.Count ?? 1;
                    int target = Math.Max(1, Math.Min(data.slideIndex, total));
                    _app.ActiveWindow.View.GotoSlide(target);
                }
                Logger.Log($"GotoSlide({data.slideIndex})");
            });
        }

        // ── POST /next  and  POST /prev ──────────────────────────────────────
        // Skips hidden zoom slides so navigation always lands on visible originals.
        private string HandleStep(string direction)
        {
            return RunOnSTA(() =>
            {
                var prs = _app.ActivePresentation;
                if (prs == null) return;

                if (_app.SlideShowWindows.Count > 0)
                {
                    var view = _app.SlideShowWindows[1].View;
                    int current = view.CurrentShowPosition;
                    int target = FindNextVisible(prs, current, direction);
                    if (target > 0)
                    {
                        view.GotoSlide(target, Microsoft.Office.Core.MsoTriState.msoFalse);
                        SkipAllAnimations(view);
                    }
                }
                else
                {
                    int current = _app.ActiveWindow.View.Slide.SlideIndex;
                    int target = FindNextVisible(prs, current, direction);
                    if (target > 0) _app.ActiveWindow.View.GotoSlide(target);
                }
                Logger.Log($"Step {direction}");
            });
        }

        // Returns the next/prev non-hidden slide index, or -1 if at the boundary.
        private static int FindNextVisible(
            PowerPoint.Presentation prs, int current, string direction)
        {
            int step = direction == "next" ? 1 : -1;
            int target = current + step;
            int total = prs.Slides.Count;

            while (target >= 1 && target <= total)
            {
                try
                {
                    bool hidden = prs.Slides[target].SlideShowTransition.Hidden ==
                                  Microsoft.Office.Core.MsoTriState.msoTrue;
                    if (!hidden) return target;
                }
                catch { return target; }
                target += step;
            }
            return -1;
        }

        // ── GET /status ──────────────────────────────────────────────────────
        private string HandleStatus()
        {
            try
            {
                bool slideshowRunning = _app.SlideShowWindows.Count > 0;
                int currentSlide = 0, totalSlides = 0;

                if (slideshowRunning)
                {
                    currentSlide = _app.SlideShowWindows[1].View.CurrentShowPosition;
                    totalSlides = _app.ActivePresentation?.Slides.Count ?? 0;
                }
                else if (_app.ActivePresentation != null)
                {
                    totalSlides = _app.ActivePresentation.Slides.Count;
                    currentSlide = _app.ActiveWindow.View.Slide.SlideIndex;
                }

                return Json(new
                {
                    ok = true,
                    slideshowRunning,
                    currentSlide,
                    totalSlides,
                    zoomSlidesReady = _zoomMap.Count > 0
                });
            }
            catch (Exception ex) { return Json(new { ok = false, error = ex.Message }); }
        }

        // ── FindAllZoomTargets ────────────────────────────────────────────────
        //
        // Returns ALL qualifying content shapes on a slide (not just the best one).
        // A slide with two side-by-side images returns both.
        //
        // Three filters:
        //   Area ≥ 5%   — excludes logos (~1–3%)
        //   Area ≤ 85%  — excludes already-full-slide images
        //   Centre in inner 70% — excludes corner branding / footer elements
        //
        // Priority within type: Charts before Pictures (by area, largest first).
        private static List<PowerPoint.Shape> FindAllZoomTargets(
            PowerPoint.Slide slide, float slideW, float slideH)
        {
            float slideArea = slideW * slideH;
            float minArea = slideArea * 0.05f;
            float maxArea = slideArea * 0.85f;
            float edgeL = slideW * 0.15f, edgeR = slideW * 0.85f;
            float edgeT = slideH * 0.15f, edgeB = slideH * 0.85f;

            var charts = new List<Tuple<float, PowerPoint.Shape>>();
            var pictures = new List<Tuple<float, PowerPoint.Shape>>();

            foreach (PowerPoint.Shape s in slide.Shapes)
            {
                try
                {
                    float area = s.Width * s.Height;
                    if (area < minArea || area > maxArea) continue;

                    float cx = s.Left + s.Width / 2f;
                    float cy = s.Top + s.Height / 2f;
                    if (cx < edgeL || cx > edgeR || cy < edgeT || cy > edgeB) continue;

                    switch (s.Type)
                    {
                        case Microsoft.Office.Core.MsoShapeType.msoChart:
                            charts.Add(Tuple.Create(area, s));
                            break;
                        case Microsoft.Office.Core.MsoShapeType.msoPicture:
                        case Microsoft.Office.Core.MsoShapeType.msoLinkedPicture:
                            pictures.Add(Tuple.Create(area, s));
                            break;
                    }
                }
                catch { }
            }

            // Charts take priority, then pictures — each group sorted largest first
            var result = charts.OrderByDescending(t => t.Item1).Select(t => t.Item2).ToList();
            result.AddRange(pictures.OrderByDescending(t => t.Item1).Select(t => t.Item2));

            Logger.Log(result.Count > 0
                ? $"FindAllZoomTargets slide {slide.SlideIndex}: {result.Count} shape(s): " +
                  string.Join(", ", result.Select(s => $"'{s.Name}'"))
                : $"FindAllZoomTargets slide {slide.SlideIndex}: none");

            return result;
        }

        // ── GetZone ───────────────────────────────────────────────────────────
        //
        // Divides the slide into a 3×3 grid and returns the zone name for the
        // cell that contains the centre of the given shape.
        //
        //  top-left    | top-center    | top-right
        //  middle-left | middle-center | middle-right
        //  bottom-left | bottom-center | bottom-right
        private static string GetZone(
            PowerPoint.Shape shape, float slideW, float slideH)
        {
            float cx = shape.Left + shape.Width / 2f;
            float cy = shape.Top + shape.Height / 2f;
            string col = cx < slideW / 3f ? "left" : (cx > 2 * slideW / 3f ? "right" : "center");
            string row = cy < slideH / 3f ? "top" : (cy > 2 * slideH / 3f ? "bottom" : "middle");
            return $"{row}-{col}";
        }

        // ── Helpers ───────────────────────────────────────────────────────────

        private string RunOnSTA(Action action)
        {
            Exception caught = null;
            var t = new Thread(() =>
            {
                try { action(); }
                catch (Exception ex) { caught = ex; Logger.Log($"STA error: {ex.Message}"); }
            });
            t.SetApartmentState(ApartmentState.STA);
            t.Start();
            t.Join(30_000);
            return caught != null
                ? Json(new { ok = false, error = caught.Message })
                : Json(new { ok = true });
        }

        private void SkipAllAnimations(PowerPoint.SlideShowView view)
        {
            try
            {
                if (view.GetClickCount() <= 0) return;
                int safety = 0;
                while (view.GetClickIndex() < view.GetClickCount() && safety++ < 50)
                {
                    view.Next();
                    Thread.Sleep(30);
                }
            }
            catch (Exception ex) { Logger.Log($"SkipAnimations: {ex.Message}"); }
        }

        private static string Json(object obj) =>
            new JavaScriptSerializer().Serialize(obj);
    }

    // ── Request DTOs ──────────────────────────────────────────────────────────
    public class GotoRequest { public int slideIndex { get; set; } }
    public class ZoomRequest
    {
        public string direction { get; set; }
        public string zone { get; set; }  // optional, e.g. "middle-left"
    }
}