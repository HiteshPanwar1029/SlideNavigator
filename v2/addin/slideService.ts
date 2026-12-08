// ─────────────────────────────────────────────────────────────────────────────
//  slideService.ts  (v2.0)
//
//  WHAT CHANGED FROM v1.0:
//    v1.0 used a WebSocket connection directly to the VSTO bridge:
//      ws://localhost:5001/  →  BridgeServer.cs (VSTO, .NET Framework)
//
//    v2.0 uses the Chrome Native Messaging relay pattern:
//      slideService  →  chrome.runtime.sendMessage(RELAY_EXTENSION_ID)
//                    →  slidenavigator-relay-extension (background service worker)
//                    →  chrome.runtime.sendNativeMessage("com.slidenavigator.host")
//                    →  SlideNavigatorHost.exe  (Native Messaging Host, .NET 8)
//                    →  PowerPoint COM
//
//  WHY THE RELAY EXTENSION IS REQUIRED:
//    chrome.runtime.sendNativeMessage() is only available to browser extensions.
//    The Office.js add-in runs as a plain web page inside Edge WebView2 — it
//    has no chrome.runtime.* access of its own.  The relay extension acts as a
//    thin bridge: it receives messages from the add-in (via chrome.runtime.sendMessage,
//    which web pages CAN call if they know the extension ID and the extension
//    declares "externally_connectable"), forwards them to the native host, and
//    returns the response.
//
//  FALLBACK:
//    If the relay extension is not installed (RELAY_EXTENSION_ID is not set or
//    the extension is not found), every command falls back to Office.js navigation
//    (goToByIdAsync) which works in edit mode and windowed slideshow but not
//    fullscreen.  This matches v1.0 fallback behaviour.
//
//  PUSH EVENTS (slideChanged, showStarted, showEnded):
//    In v1.0 these arrived over the WebSocket.  In v2.0 the relay extension
//    polls for them and forwards them via chrome.runtime.onMessageExternal.
//    Register handlers via registerBridgeCallbacks() exactly as in v1.0.
//
//  NO CHANGES REQUIRED IN:
//    App.tsx, commandService.ts, matchingService.ts, speechService.ts,
//    dialog.html, manifest.xml, types.ts
//    The public API of this file is identical to v1.0.
// ─────────────────────────────────────────────────────────────────────────────

import { SlideData } from "../types/types";

// ── Configuration ──────────────────────────────────────────────────────────────
//
// Set this to the installed extension ID of slidenavigator-relay-extension.
// Find it at edge://extensions/ after loading the unpacked extension.
// In production (Store distribution), this will be a fixed, stable ID.
//
// IMPORTANT: This ID must also be listed in the relay extension's manifest.json
// under "externally_connectable" → "matches" for the connection to be allowed.
//
const RELAY_EXTENSION_ID = "YOUR_RELAY_EXTENSION_ID_HERE";

// How long to wait for a response from the native host before timing out (ms)
const COMMAND_TIMEOUT_MS = 8000;

// How long to wait for a ping response before declaring the relay unavailable (ms)
const PING_TIMEOUT_MS = 2000;

// ── State ──────────────────────────────────────────────────────────────────────

let _relayAvailable   = false;
let _zoomMap          = new Map<number, number>(); // origSlideIndex → dupeSlideIndex
let _currentSlide     = 1;

// Callbacks registered by App.tsx to receive push events from the native host
const _pushCallbacks: {
  onSlideChanged?: (slideIndex: number, totalSlides: number) => void;
  onShowStarted?:  (totalSlides: number) => void;
  onShowEnded?:    () => void;
} = {};

// ── Push event listener ────────────────────────────────────────────────────────
//
// The relay extension sends push events to the add-in via
// chrome.runtime.onMessageExternal.  We listen for them here.
//
// In Edge WebView2 (Office.js add-in context), window.chrome is available but
// may not have a runtime.onMessageExternal.  We guard all chrome.* access.

function setupPushListener(): void {
  try {
    const cr = (window as any).chrome?.runtime;
    if (!cr?.onMessageExternal?.addListener) return;

    cr.onMessageExternal.addListener(
      (message: any, sender: any) => {
        if (sender.id !== RELAY_EXTENSION_ID) return;
        if (!message?.type) return;

        switch (message.type) {
          case "slideChanged":
            _currentSlide = message.slideIndex;
            _pushCallbacks.onSlideChanged?.(message.slideIndex, message.totalSlides);
            break;
          case "showStarted":
            _pushCallbacks.onShowStarted?.(message.totalSlides);
            break;
          case "showEnded":
            _pushCallbacks.onShowEnded?.();
            break;
        }
      }
    );
  } catch {
    // chrome.runtime not available — push events will not work, but commands still will
  }
}

// Initialise the push listener immediately when this module is imported
setupPushListener();

// ── Relay communication ────────────────────────────────────────────────────────

/**
 * Sends a command to the native host via the relay extension.
 * Returns the parsed JSON response object.
 * Throws if the relay is unavailable or the command times out.
 */
async function sendToHost(command: Record<string, unknown>): Promise<any> {
  const cr = (window as any).chrome?.runtime;
  if (!cr?.sendMessage) {
    throw new Error("chrome.runtime.sendMessage not available in this context");
  }

  return new Promise<any>((resolve, reject) => {
    const timer = setTimeout(() => {
      reject(new Error(`Command '${command.type}' timed out after ${COMMAND_TIMEOUT_MS}ms`));
    }, COMMAND_TIMEOUT_MS);

    cr.sendMessage(
      RELAY_EXTENSION_ID,
      { type: "nativeCommand", command },
      (response: any) => {
        clearTimeout(timer);
        if (cr.lastError) {
          reject(new Error(cr.lastError.message ?? "Extension relay error"));
          return;
        }
        resolve(response);
      }
    );
  });
}

// ── Public API (identical surface to v1.0) ─────────────────────────────────────

/**
 * Registers callbacks for push events sent from the native host.
 * Call this once in App.tsx useEffect at mount — identical to v1.0.
 */
export function registerBridgeCallbacks(callbacks: {
  onSlideChanged?: (slideIndex: number, totalSlides: number) => void;
  onShowStarted?:  (totalSlides: number) => void;
  onShowEnded?:    () => void;
}): void {
  Object.assign(_pushCallbacks, callbacks);
}

/**
 * Attempts to contact the native host via the relay extension.
 * Sets _relayAvailable based on whether the ping succeeds.
 * Call this once after "Read My Slides" — identical to v1.0's connectBridge().
 */
export async function connectBridge(): Promise<void> {
  if (RELAY_EXTENSION_ID === "YOUR_RELAY_EXTENSION_ID_HERE") {
    console.warn("[slideService] RELAY_EXTENSION_ID is not configured — relay unavailable");
    _relayAvailable = false;
    return;
  }

  try {
    const pingPromise = sendToHost({ type: "ping" });
    const timeoutPromise = new Promise<never>((_, reject) =>
      setTimeout(() => reject(new Error("Ping timeout")), PING_TIMEOUT_MS)
    );
    const response = await Promise.race([pingPromise, timeoutPromise]);
    _relayAvailable = response?.ok === true;
    console.log(`[slideService] Relay ping ${_relayAvailable ? "OK" : "failed"}`, response);
  } catch (err) {
    _relayAvailable = false;
    console.warn("[slideService] Relay not available:", err);
  }
}

export function isBridgeConnected(): boolean {
  return _relayAvailable;
}

// ── Slide reading ──────────────────────────────────────────────────────────────

/**
 * Reads all slides from the active PowerPoint presentation via Office.js.
 * Unchanged from v1.0 — this always uses Office.js, never the bridge.
 */
export async function indexSlides(): Promise<SlideData[]> {
  return PowerPoint.run(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items");
    await context.sync();

    const result: SlideData[] = [];

    for (let i = 0; i < slides.items.length; i++) {
      const slide = slides.items[i];
      slide.shapes.load("items");
      await context.sync();

      let title    = "";
      let bodyText = "";

      for (const shape of slide.shapes.items) {
        if (shape.textFrame) {
          shape.textFrame.load("text");
        }
      }
      await context.sync();

      for (const shape of slide.shapes.items) {
        const text = shape.textFrame?.text?.trim() ?? "";
        if (!text) continue;

        const nameLower = shape.name?.toLowerCase() ?? "";
        if (
          nameLower.includes("title") ||
          nameLower.includes("subtitle")
        ) {
          title = title || text;
        } else {
          bodyText += (bodyText ? " " : "") + text;
        }
      }

      result.push({
        id:           slide.id,
        index:        i + 1,
        title:        title || `Slide ${i + 1}`,
        bodyText,
        fullText:     `${title} ${bodyText}`.trim(),
        tfidfVector:  new Map(),
      });
    }

    return result;
  });
}

// ── Navigation ─────────────────────────────────────────────────────────────────

/**
 * Navigates to a specific slide by 1-based index.
 * Uses the native host if available, falls back to Office.js.
 */
export async function navigateToSlide(slideId: string, slideIndex: number): Promise<void> {
  _currentSlide = slideIndex;

  if (_relayAvailable) {
    try {
      const res = await sendToHost({ type: "goto", slideIndex });
      if (res?.ok) return;
      console.warn("[slideService] goto failed:", res?.error);
    } catch (err) {
      console.warn("[slideService] goto threw, falling back:", err);
    }
  }

  // Office.js fallback (windowed slideshow / edit mode only)
  await navigateViaOfficeJs(slideId, slideIndex);
}

/**
 * Navigates to the next non-hidden slide.
 * @param currentIndex 1-based index of the currently displayed slide
 */
export async function nextSlide(currentIndex: number): Promise<void> {
  if (_relayAvailable) {
    try {
      const res = await sendToHost({ type: "next" });
      if (res?.ok) return;
    } catch { /* fall through */ }
  }
  await navigateViaOfficeJs("", currentIndex + 1);
}

/**
 * Navigates to the previous non-hidden slide.
 * @param currentIndex 1-based index of the currently displayed slide
 */
export async function prevSlide(currentIndex: number): Promise<void> {
  if (_relayAvailable) {
    try {
      const res = await sendToHost({ type: "prev" });
      if (res?.ok) return;
    } catch { /* fall through */ }
  }
  await navigateViaOfficeJs("", Math.max(1, currentIndex - 1));
}

export async function firstSlide(): Promise<void> {
  await navigateToSlide("", 1);
}

export async function lastSlide(totalSlides: number): Promise<void> {
  await navigateToSlide("", totalSlides);
}

// ── Zoom ───────────────────────────────────────────────────────────────────────

/**
 * Prepares zoom-duplicate slides via the native host.
 * Must be called after indexSlides() — identical to v1.0.
 */
export async function prepareZoomSlides(): Promise<void> {
  if (!_relayAvailable) return;

  try {
    const res = await sendToHost({ type: "prepare-zoom" });
    if (res?.ok && res.zoomMap) {
      _zoomMap.clear();
      for (const [k, v] of Object.entries(res.zoomMap as Record<string, number>)) {
        _zoomMap.set(parseInt(k, 10), v);
      }
      console.log(`[slideService] Zoom map loaded: ${_zoomMap.size} entries`);
    }
  } catch (err) {
    console.warn("[slideService] prepare-zoom failed:", err);
  }
}

/**
 * Navigates to the zoom-duplicate slide for the current slide.
 * @param zone  Optional zone string e.g. "middle-left" (v2.0 extends this to multi-target)
 */
export async function zoomIn(zone?: string): Promise<void> {
  if (!_relayAvailable) return;

  try {
    await sendToHost({ type: "zoom", direction: "in", zone: zone ?? null });
  } catch (err) {
    console.warn("[slideService] zoom-in failed:", err);
  }
}

/**
 * Returns from the zoom-duplicate slide to the original slide.
 */
export async function zoomOut(): Promise<void> {
  if (!_relayAvailable) return;

  try {
    await sendToHost({ type: "zoom", direction: "out" });
  } catch (err) {
    console.warn("[slideService] zoom-out failed:", err);
  }
}

/**
 * Returns true if the current slide has a prepared zoom duplicate.
 */
export function hasZoomSlide(slideIndex: number): boolean {
  return _zoomMap.has(slideIndex);
}

/**
 * Deletes all hidden zoom-duplicate slides.
 * Called automatically on add-in unload via Office.addin.onUnload.
 */
export async function cleanupZoomSlides(): Promise<void> {
  if (!_relayAvailable) return;

  try {
    await sendToHost({ type: "cleanup-zoom" });
    _zoomMap.clear();
  } catch (err) {
    console.warn("[slideService] cleanup-zoom failed:", err);
  }
}

// ── Internal Office.js fallback ────────────────────────────────────────────────

/**
 * Navigates via Office.js goToByIdAsync.
 * Works in edit mode and windowed slideshow; does NOT work in fullscreen slideshow.
 * This is the same fallback used in v1.0.
 */
async function navigateViaOfficeJs(slideId: string, slideIndex: number): Promise<void> {
  return new Promise<void>((resolve) => {
    try {
      Office.context.document.goToByIdAsync(
        slideIndex,
        Office.GoToType.Slide,
        (_result) => resolve()
      );
    } catch {
      resolve(); // swallow — best effort
    }
  });
}
