import * as React from "react";
import { useState, useEffect, useRef, useCallback } from "react";
import { SlideData, AppStatus, NavigationEvent } from "../types/types";
import { indexSlides, navigateToSlide, nextSlide, prevSlide, firstSlide, lastSlide, zoomIn, zoomOut, prepareZoomSlides, cleanupZoomSlides, hasZoomSlide } from "../services/slideService";
import { matchingService } from "../services/matchingService";
import { commandService, CommandMatch } from "../services/commandService";

// ─────────────────────────────────────────────
//  CONFIG
// ─────────────────────────────────────────────
const CONFIDENCE_THRESHOLD = 0.35;
const CONSECUTIVE_REQUIRED = 2;
const COOLDOWN_MS = 4000;
const DIALOG_URL = "https://localhost:3000/dialog.html";

// ─────────────────────────────────────────────
//  STYLES
// ─────────────────────────────────────────────
const S = {
  container: {
    fontFamily: "'Segoe UI', Arial, sans-serif",
    fontSize: 13, color: "#333", padding: 14, maxWidth: 340,
  } as React.CSSProperties,
  header: {
    background: "#1F4E79", color: "#fff", borderRadius: 6,
    padding: "10px 14px", marginBottom: 12,
  } as React.CSSProperties,
  title: { fontSize: 16, fontWeight: 700, margin: 0 } as React.CSSProperties,
  subtitle: { fontSize: 11, opacity: 0.8, marginTop: 2 } as React.CSSProperties,
  card: {
    background: "#f5f7fa", border: "1px solid #dde3ea",
    borderRadius: 6, padding: "10px 12px", marginBottom: 10,
  } as React.CSSProperties,
  label: {
    fontSize: 10, fontWeight: 700, textTransform: "uppercase" as const,
    letterSpacing: 0.5, color: "#888", marginBottom: 4,
  },
  btnPrimary: {
    background: "#2E75B6", color: "#fff", border: "none", borderRadius: 4,
    padding: "9px 18px", fontSize: 13, fontWeight: 600, cursor: "pointer",
    width: "100%", marginBottom: 8,
  } as React.CSSProperties,
  btnDanger: {
    background: "#C00000", color: "#fff", border: "none", borderRadius: 4,
    padding: "9px 18px", fontSize: 13, fontWeight: 600, cursor: "pointer",
    width: "100%", marginBottom: 8,
  } as React.CSSProperties,
  btnSecondary: {
    background: "#fff", color: "#2E75B6", border: "1px solid #2E75B6",
    borderRadius: 4, padding: "7px 14px", fontSize: 12, cursor: "pointer",
    width: "100%", marginBottom: 8,
  } as React.CSSProperties,
  statusDot: (color: string) => ({
    display: "inline-block", width: 8, height: 8,
    borderRadius: "50%", background: color, marginRight: 6,
  } as React.CSSProperties),
  transcript: {
    background: "#fff", border: "1px solid #dde3ea", borderRadius: 4,
    padding: "8px 10px", fontSize: 12, color: "#444",
    minHeight: 60, maxHeight: 100, overflowY: "auto" as const,
    lineHeight: 1.5, fontStyle: "italic",
  },
  matchSlide: {
    background: "#e8f4e8", border: "1px solid #b2d4b2", borderRadius: 4,
    padding: "8px 10px", fontSize: 13, fontWeight: 600, color: "#1a5c1a",
  },
  confidence: (score: number) => ({
    height: 6, borderRadius: 3, marginTop: 4,
    background: `linear-gradient(to right, #2E75B6 ${score * 100}%, #e0e0e0 ${score * 100}%)`,
  } as React.CSSProperties),
  slideList: { maxHeight: 160, overflowY: "auto" as const, marginTop: 6 },
  slideItem: (active: boolean) => ({
    padding: "5px 8px", borderRadius: 3, marginBottom: 3, cursor: "pointer",
    display: "flex", gap: 8, fontSize: 12,
    background: active ? "#d6e4f0" : "#fff",
    border: active ? "1px solid #2E75B6" : "1px solid #eee",
  } as React.CSSProperties),
  slideNum: { color: "#999", minWidth: 22, fontSize: 11 },
  errorBox: {
    background: "#fff3cd", border: "1px solid #ffc107", borderRadius: 4,
    padding: "8px 10px", fontSize: 12, color: "#856404", marginBottom: 10,
  },
  infoBox: {
    background: "#d6e4f0", border: "1px solid #2E75B6", borderRadius: 4,
    padding: "8px 10px", fontSize: 11, color: "#1F4E79", marginBottom: 10,
  },
  logItem: {
    fontSize: 11, padding: "3px 0",
    borderBottom: "1px solid #f0f0f0", color: "#555",
  },
};

const statusColors: Record<AppStatus, string> = {
  idle: "#aaa", indexing: "#f5a623", ready: "#2E75B6",
  listening: "#1a8a1a", navigating: "#9b59b6", error: "#C00000",
};
const statusLabels: Record<AppStatus, string> = {
  idle: "Not started", indexing: "Reading slides...", ready: "Ready to listen",
  listening: "Listening (dialog open)", navigating: "Navigating", error: "Error",
};

// ─────────────────────────────────────────────
//  MAIN COMPONENT
// ─────────────────────────────────────────────
const App: React.FC = () => {
  const [status, setStatus]                       = useState<AppStatus>("idle");
  const [slides, setSlides]                       = useState<SlideData[]>([]);
  const [transcript, setTranscript]               = useState("");
  const [matchedSlide, setMatchedSlide]           = useState<SlideData | null>(null);
  const [confidence, setConfidence]               = useState(0);
  const [matchedTerms, setMatchedTerms]           = useState<string[]>([]);
  const [currentSlideIndex, setCurrentSlideIndex] = useState(1);
  const [navigationLog, setNavigationLog]         = useState<NavigationEvent[]>([]);
  const [errorMsg, setErrorMsg]                   = useState("");
  const [dialogOpen, setDialogOpen]               = useState(false);
  const [lastCommand, setLastCommand]             = useState<string>("");  // last triggered command label
  const [locked, setLocked]                       = useState(false);

  const consecutiveRef  = useRef<{ slideId: string; count: number } | null>(null);
  // Set to true when a command phrase has been partially detected in interim results.
  // While true, TF-IDF matching is suppressed so commands never lose to slide matching.
  const commandPendingRef    = useRef<boolean>(false);
  // After any command fires, block TF-IDF for this many ms.
  // Prevents accumulated buffer speech from navigating right after a command.
  const postCommandCooldownRef = useRef<number>(0);
  const POST_COMMAND_COOLDOWN_MS = 3000;
  const lastNavTimeRef  = useRef<number>(0);
  const currentSlideRef = useRef<number>(1);
  const dialogRef       = useRef<Office.Dialog | null>(null);

  // FIX 6: Refs that mirror React state so that callbacks with empty dependency
  // arrays (handleTranscript, executeCommand) always read the current value
  // without capturing a stale closure from mount time.
  //
  // Problem: useCallback with [] deps captures state values once at mount.
  // - locked state: stays false inside handleTranscript even after user says
  //   "stop navigation", because the callback was created when locked=false.
  // - slides: totalSlides=0 in executeCommand for LAST_SLIDE command because
  //   slides was [] at mount time.
  //
  // Solution: mirror both in a ref, update via useEffect, read ref in callbacks.
  const lockedRef = useRef<boolean>(false);
  const slidesRef = useRef<SlideData[]>([]);

  useEffect(() => { currentSlideRef.current = currentSlideIndex; }, [currentSlideIndex]);
  useEffect(() => { lockedRef.current = locked; }, [locked]);
  useEffect(() => { slidesRef.current = slides; }, [slides]);

  // ── Index slides ─────────────────────────────────────────────────────────
  const handleIndexSlides = useCallback(async () => {
    setStatus("indexing");
    setErrorMsg("");
    try {
      const slideData = await indexSlides();
      matchingService.buildIndex(slideData);
      setSlides(slideData);
      // Prepare zoom duplicate slides after indexing
      await prepareZoomSlides();
      setStatus("ready");
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      setErrorMsg(`Failed to read slides: ${msg}`);
      setStatus("error");
    }
  }, []);

  // ── Handle a transcript message from the dialog ───────────────────────────
  // ── Execute a detected voice command ──────────────────────────────────────
  const executeCommand = useCallback(async (cmd: CommandMatch) => {
    setLastCommand(cmd.label);
    // Clear after 3s
    setTimeout(() => setLastCommand(""), 3000);

    // Tell dialog to clear accumulated text so command words
    // don't bleed into the next slide match
    try {
      dialogRef.current?.messageChild(JSON.stringify({ type: "clear" }));
    } catch { /* ok */ }

    // Read from ref — not from slides state, which is stale in this closure
    const totalSlides = slidesRef.current.length;

    // Block TF-IDF for POST_COMMAND_COOLDOWN_MS after any command fires.
    postCommandCooldownRef.current = Date.now();

    switch (cmd.action) {
      case "NEXT_SLIDE":  await nextSlide(currentSlideRef.current);  break;
      case "PREV_SLIDE":  await prevSlide(currentSlideRef.current);  break;
      case "FIRST_SLIDE": await firstSlide();             break;
      case "LAST_SLIDE":  await lastSlide(totalSlides);   break;
      case "ZOOM_IN":     await zoomIn(cmd.zone);           break;
      case "ZOOM_OUT":    await zoomOut();                break;
      case "LOCK_NAV":    setLocked(true);  lockedRef.current = true;  break;
      case "UNLOCK_NAV":  setLocked(false); lockedRef.current = false; break;
    }
  }, []);

  // ── Handle a transcript message from the dialog ───────────────────────────
  //
  // Two values arrive from the dialog on every speech event:
  //
  //   text    — the full 30-word accumulated rolling buffer.
  //             Used for TF-IDF slide matching only, because content matching
  //             benefits from more context.
  //
  //   segment — only the words spoken in the CURRENT utterance (interim or final).
  //             Used for command detection only.
  //
  // WHY SEPARATE?
  //   Using the full accumulated buffer for command detection causes a subtle
  //   but serious bug: after a command fires and the buffer is cleared in the
  //   dialog, there is a 50-200 ms gap before the clear message is processed.
  //   During this gap, speech events continue to arrive with the OLD accumulated
  //   text. If that old text ends with a command phrase, the command fires again
  //   (double-execution). Worse: if the user is already saying something new,
  //   the interim is appended to the un-cleared accumulated, producing combined
  //   text that may match a DIFFERENT command at its tail — firing the wrong action.
  //
  //   Using segment instead pins command detection to what the user is
  //   saying RIGHT NOW. Stale text from the buffer cannot interfere.
  const handleTranscript = useCallback((text: string, segment: string, isFinal: boolean) => {
    setTranscript(text);

    if (lockedRef.current) return;

    // ── COMMAND DETECTION ────────────────────────────────────────────────
    //
    // Layer 1 — Command in current segment (both interim and final):
    //   detect() is called on 'segment' — only the words just spoken.
    //   A command phrase at the end of the segment fires (on final) or
    //   marks pending (on interim).
    //
    // Layer 2 — Potential command prefix (interim only):
    //   If the last word of the segment is the opening word of any command
    //   phrase (e.g. "go", "zoom", "let's"), suppress TF-IDF immediately.
    //   This prevents "go" (before "go back" arrives) from triggering
    //   TF-IDF navigation on the current partial utterance.
    //
    // Layer 3 — Post-command cooldown:
    //   After any command fires, block TF-IDF for 3 seconds so
    //   accumulated buffer speech cannot cause spurious navigation.

    const cmd = commandService.detect(segment);

    if (cmd) {
      if (isFinal) {
        commandPendingRef.current = false;
        consecutiveRef.current = null;
        executeCommand(cmd);
        return;
      } else {
        // Full phrase in interim — mark pending, execute on final
        commandPendingRef.current = true;
        return;
      }
    }

    // Layer 2: last word of segment is the start of a command phrase — suppress TF-IDF
    if (!isFinal && commandService.mightBeCommand(segment)) {
      commandPendingRef.current = true;
      return;
    }

    // Final result with no command — clear pending flag
    if (isFinal) commandPendingRef.current = false;

    // Still pending from a previous interim — keep suppressing
    if (commandPendingRef.current) return;

    // Layer 3: post-command cooldown — suppress TF-IDF for 3s after any command
    if (Date.now() - postCommandCooldownRef.current < POST_COMMAND_COOLDOWN_MS) return;

    const result = matchingService.match(text, CONFIDENCE_THRESHOLD);
    setConfidence(result.confidence);
    setMatchedTerms(result.matchedTerms);

    // Send match info back to dialog so it can display it
    if (dialogRef.current && result.slide) {
      try {
        dialogRef.current.messageChild(JSON.stringify({
          type: "match",
          slideTitle: result.slide.title,
          confidence: result.confidence,
        }));
      } catch { /* dialog may be closing */ }
    }

    if (!result.slide) {
      if (isFinal) consecutiveRef.current = null;
      return;
    }

    setMatchedSlide(result.slide);

    const prev = consecutiveRef.current;
    if (prev && prev.slideId === result.slide.id) {
      consecutiveRef.current = { slideId: result.slide.id, count: prev.count + 1 };
    } else {
      consecutiveRef.current = { slideId: result.slide.id, count: 1 };
    }

    const now = Date.now();
    const cooldownOk = now - lastNavTimeRef.current > COOLDOWN_MS;
    const notCurrentSlide = result.slide.index !== currentSlideRef.current;

    if (
      consecutiveRef.current.count >= CONSECUTIVE_REQUIRED &&
      cooldownOk &&
      notCurrentSlide
    ) {
      lastNavTimeRef.current = now;
      consecutiveRef.current = null;

      // Tell dialog to clear its accumulated text
      try {
        dialogRef.current?.messageChild(JSON.stringify({ type: "clear" }));
      } catch { /* ok */ }

      setStatus("navigating");
      setCurrentSlideIndex(result.slide.index);
      currentSlideRef.current = result.slide.index;

      const event: NavigationEvent = {
        timestamp: now,
        slideIndex: result.slide.index,
        slideTitle: result.slide.title,
        triggeredBy: text.slice(-80),
        confidence: result.confidence,
      };
      setNavigationLog(prev => [event, ...prev].slice(0, 20));

      navigateToSlide(result.slide.id, result.slide.index)
        .then(() => setStatus("listening"))
        .catch(() => setStatus("listening"));
    }
  }, []);

  const handleStartListening = useCallback(() => {
    setStatus("listening");
    setErrorMsg("");
    consecutiveRef.current = null;

    Office.context.ui.displayDialogAsync(
      DIALOG_URL,
      {
        height: 22,
        width: 22,
        displayInIframe: false,
        promptBeforeOpen: false,
      },
      (asyncResult) => {
        if (asyncResult.status === Office.AsyncResultStatus.Failed) {
          setErrorMsg(`Could not open dialog: ${asyncResult.error.message}`);
          setStatus("ready");
          return;
        }

        const dialog = asyncResult.value;
        dialogRef.current = dialog;
        setDialogOpen(true);

        // ── Receive transcript messages from dialog ──
        dialog.addEventHandler(
          Office.EventType.DialogMessageReceived,
          (args: any) => {
            try {
              const msg = JSON.parse(args.message);
              if (msg.type === "transcript") {
                // msg.segment = current utterance only  (for command detection)
                // msg.text    = full accumulated buffer  (for TF-IDF)
                // Fall back to text for segment if the dialog is an older build.
                handleTranscript(msg.text, msg.segment ?? msg.text, msg.isFinal);
              }
            } catch { /* ignore bad messages */ }
          }
        );

        // ── Handle dialog closed by user (X button) ──
        dialog.addEventHandler(
          Office.EventType.DialogEventReceived,
          (args: any) => {
            if (args.error === 12006) {
              // 12006 = user closed the dialog
              dialogRef.current = null;
              setDialogOpen(false);
              setStatus("ready");
              setTranscript("");
              setMatchedSlide(null);
              setConfidence(0);
            }
          }
        );
      }
    );
  }, [handleTranscript]);

  // ── Close the dialog and stop listening ──────────────────────────────────
  const handleStopListening = useCallback(async () => {
    if (dialogRef.current) {
      try { dialogRef.current.close(); } catch { /* ok */ }
      dialogRef.current = null;
    }
    setDialogOpen(false);
    setStatus("ready");
    setTranscript("");
    setMatchedSlide(null);
    setConfidence(0);
  }, []);

  // ── Manual slide click ────────────────────────────────────────────────────
  const handleSlideClick = useCallback(async (slide: SlideData) => {
    try {
      await navigateToSlide(slide.id, slide.index);
      setCurrentSlideIndex(slide.index);
      currentSlideRef.current = slide.index;
    } catch (err) {
      console.error("Manual navigation failed:", err);
    }
  }, []);

  // ─────────────────────────────────────────────
  //  RENDER
  // ─────────────────────────────────────────────
  return (
    <div style={S.container}>
      <div style={S.header}>
        <div style={S.title}>🎤 SlideNavigator AI</div>
        <div style={S.subtitle}>Voice-driven slide navigation</div>
      </div>

      <div style={S.card}>
        <div style={S.label}>Status</div>
        <div style={{ display: "flex", alignItems: "center" }}>
          <span style={S.statusDot(statusColors[status])} />
          <span style={{ fontWeight: 600 }}>{statusLabels[status]}</span>
          {slides.length > 0 && (
            <span style={{ marginLeft: "auto", fontSize: 11, color: "#888" }}>
              {slides.length} slides indexed
            </span>
          )}
        </div>
      </div>

      {errorMsg && <div style={S.errorBox}>⚠️ {errorMsg}</div>}

      {status === "idle" && (
        <button style={S.btnPrimary} onClick={handleIndexSlides}>
          📊 Read My Slides
        </button>
      )}

      {status === "indexing" && (
        <button style={{ ...S.btnPrimary, opacity: 0.6, cursor: "not-allowed" }} disabled>
          ⏳ Reading slides...
        </button>
      )}

      {status === "ready" && (
        <>
          <div style={S.infoBox}>
            💡 Click Start Listening, then go fullscreen. A small floating panel will stay visible over your presentation and listen to your voice.
          </div>
          <button style={S.btnPrimary} onClick={handleStartListening}>
            🎤 Start Listening
          </button>
          <button style={S.btnSecondary} onClick={handleIndexSlides}>
            🔄 Re-read Slides
          </button>
        </>
      )}

      {(status === "listening" || status === "navigating") && (
        <>
          <div style={S.infoBox}>
            🎙️ Floating mic panel is open. You can now go fullscreen — it will stay on top.
          </div>
          <button style={S.btnDanger} onClick={handleStopListening}>
            ⏹ Stop Listening
          </button>
        </>
      )}

      {status === "error" && (
        <button style={S.btnSecondary} onClick={() => { setStatus("idle"); setErrorMsg(""); }}>
          ↩ Try Again
        </button>
      )}

      {/* Command triggered indicator */}
      {lastCommand !== "" && (
        <div style={{
          background: "#4a1a8a", color: "#fff", borderRadius: 4,
          padding: "8px 12px", marginBottom: 10, fontSize: 13, fontWeight: 600,
          display: "flex", alignItems: "center", gap: 8
        }}>
          <span>⚡</span>
          <span>Command: {lastCommand}</span>
        </div>
      )}

      {/* Live transcript (mirrored from dialog) */}
      {(status === "listening" || status === "navigating") && (
        <div style={S.card}>
          <div style={S.label}>Live Transcript</div>
          <div style={S.transcript}>
            {transcript || <span style={{ color: "#bbb" }}>Waiting for speech...</span>}
          </div>
        </div>
      )}

      {/* Current match */}
      {matchedSlide && (status === "listening" || status === "navigating") && (
        <div style={S.card}>
          <div style={S.label}>Best Match</div>
          <div style={S.matchSlide}>
            Slide {matchedSlide.index}: {matchedSlide.title}
          </div>
          <div style={{ marginTop: 6 }}>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: "#888" }}>
              <span>Confidence</span>
              <span>{Math.round(confidence * 100)}%</span>
            </div>
            <div style={S.confidence(confidence)} />
          </div>
          {matchedTerms.length > 0 && (
            <div style={{ fontSize: 11, color: "#888", marginTop: 6 }}>
              Keywords: {matchedTerms.slice(0, 6).join(", ")}
            </div>
          )}
        </div>
      )}

      {/* Slide list */}
      {slides.length > 0 && (
        <div style={S.card}>
          <div style={S.label}>Slides — click to jump</div>
          <div style={S.slideList}>
            {slides.map(slide => (
              <div
                key={slide.id}
                style={S.slideItem(slide.index === currentSlideIndex)}
                onClick={() => handleSlideClick(slide)}
              >
                <span style={S.slideNum}>#{slide.index}</span>
                <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                  {slide.title}
                </span>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Navigation log */}
      {navigationLog.length > 0 && (
        <div style={S.card}>
          <div style={S.label}>Navigation Log</div>
          {navigationLog.slice(0, 8).map((event, i) => (
            <div key={i} style={S.logItem}>
              <strong>→ Slide {event.slideIndex}</strong>: {event.slideTitle}
              <span style={{ float: "right", color: "#bbb" }}>
                {Math.round(event.confidence * 100)}%
              </span>
            </div>
          ))}
        </div>
      )}

      {/* Voice Commands Reference */}
      {slides.length > 0 && (
        <div style={S.card}>
          <div style={S.label}>Voice Commands</div>
          {commandService.getAllCommands().map((cmd, i) => (
            <div key={i} style={{
              display: "flex", justifyContent: "space-between",
              fontSize: 11, padding: "3px 0",
              borderBottom: "1px solid #f0f0f0", color: "#555"
            }}>
              <span style={{ fontStyle: "italic", color: "#888" }}>"{cmd.examplePhrase}"</span>
              <span style={{ fontWeight: 600, color: "#2E75B6", marginLeft: 8, whiteSpace: "nowrap" }}>
                {cmd.label}
              </span>
            </div>
          ))}
        </div>
      )}

      <div style={{ fontSize: 10, color: "#bbb", textAlign: "center", marginTop: 8 }}>
        Local prototype • Dialog API mode • Chrome/Edge only
      </div>
    </div>
  );
};

export default App;