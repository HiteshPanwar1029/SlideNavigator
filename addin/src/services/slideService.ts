import { SlideData } from "../types/types";

const BRIDGE_URL = "http://localhost:5001";

// ─────────────────────────────────────────────
//  BRIDGE DETECTION
// ─────────────────────────────────────────────
let bridgeAvailable: boolean | null = null;

async function isBridgeAvailable(): Promise<boolean> {
  if (bridgeAvailable !== null) return bridgeAvailable;
  try {
    const resp = await fetch(`${BRIDGE_URL}/ping`, {
      method: "GET",
      signal: AbortSignal.timeout(1000),
    });
    bridgeAvailable = resp.ok;
  } catch {
    bridgeAvailable = false;
  }
  console.log(`[slideService] VSTO bridge: ${bridgeAvailable ? "✅ available" : "❌ not available"}`);
  return bridgeAvailable;
}

// Re-check every 30s in case bridge is installed mid-session
setInterval(() => { bridgeAvailable = null; }, 30_000);

// ─────────────────────────────────────────────
//  ZOOM SLIDE MAP
//  Populated by prepareZoomSlides() after indexing.
//  Key   = original slide index (1-based)
//  Value = zoom duplicate slide index (1-based)
// ─────────────────────────────────────────────
let zoomSlideMap: Record<number, number> = {};

// ─────────────────────────────────────────────
//  SLIDE INDEXING
// ─────────────────────────────────────────────
export async function indexSlides(): Promise<SlideData[]> {
  return PowerPoint.run(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items");
    await context.sync();

    const slideDataList: SlideData[] = [];

    for (let i = 0; i < slides.items.length; i++) {
      const slide = slides.items[i];
      slide.load("id");
      slide.shapes.load("items");
      await context.sync();

      const shapes = slide.shapes.items;
      let titleText = "";
      let bodyParts: string[] = [];

      for (const shape of shapes) {
        try {
          shape.load("shapeType,name");
          shape.textFrame.load("hasText");
          await context.sync();

          if (!shape.textFrame.hasText) continue;

          shape.textFrame.textRange.load("text");
          await context.sync();

          const text = shape.textFrame.textRange.text.trim();
          if (!text) continue;

          const name = shape.name?.toLowerCase() || "";
          if (name.includes("title") || name.includes("header")) {
            if (!titleText) titleText = text;
            else bodyParts.push(text);
          } else {
            bodyParts.push(text);
          }
        } catch {
          // Skip shapes that don't support text
        }
      }

      if (!titleText && bodyParts.length > 0)
        titleText = bodyParts.shift() || `Slide ${i + 1}`;
      if (!titleText) titleText = `Slide ${i + 1}`;

      const bodyText = bodyParts.join(" ");
      slideDataList.push({
        id: slide.id,
        index: i + 1,
        title: titleText,
        bodyText,
        fullText: `${titleText} ${bodyText}`.trim(),
        tfidfVector: new Map(),
      });
    }

    return slideDataList;
  });
}

// ─────────────────────────────────────────────
//  PREPARE ZOOM SLIDES
//  Call this once after indexSlides().
//  Asks the VSTO bridge to scan the presentation,
//  create hidden zoom duplicate slides with Morph
//  transitions, and return the index mapping.
// ─────────────────────────────────────────────
export async function prepareZoomSlides(): Promise<void> {
  if (!(await isBridgeAvailable())) {
    console.log("[slideService] Bridge not available — zoom slides not prepared");
    return;
  }

  try {
    const resp = await fetch(`${BRIDGE_URL}/prepare-zoom`, {
      method: "POST",
      signal: AbortSignal.timeout(30_000), // allow up to 30s for large presentations
    });

    const data = await resp.json();

    if (data.ok) {
      console.log("[slideService] Zoom targets prepared on bridge");
    } else {
      console.warn("[slideService] prepare-zoom failed:", data.error);
    }
  } catch (err) {
    console.warn("[slideService] prepare-zoom error:", err);
  }
}

// ─────────────────────────────────────────────
//  CLEANUP ZOOM SLIDES
//  Call when stopping the add-in or re-indexing.
// ─────────────────────────────────────────────
export async function cleanupZoomSlides(): Promise<void> {
  if (!(await isBridgeAvailable())) return;
  try {
    await fetch(`${BRIDGE_URL}/cleanup-zoom`, {
      method: "POST",
      signal: AbortSignal.timeout(10_000),
    });
    zoomSlideMap = {};
  } catch { /* best effort */ }
}

// ─────────────────────────────────────────────
//  NAVIGATION
// ─────────────────────────────────────────────
export async function navigateToSlide(slideId: string, slideIndex: number): Promise<void> {
  if (await isBridgeAvailable()) {
    await navigateViaBridge(slideIndex);
  } else {
    await navigateViaOfficeJs(slideId, slideIndex);
  }
}

async function navigateViaBridge(slideIndex: number): Promise<void> {
  try {
    const resp = await fetch(`${BRIDGE_URL}/goto`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ slideIndex }),
      signal: AbortSignal.timeout(5000),
    });
    const data = await resp.json();
    if (!data.ok) await navigateViaOfficeJs("", slideIndex);
  } catch {
    bridgeAvailable = false;
    await navigateViaOfficeJs("", slideIndex);
  }
}

async function navigateViaOfficeJs(slideId: string, slideIndex: number): Promise<void> {
  const success = await new Promise<boolean>((resolve) => {
    Office.context.document.goToByIdAsync(
      slideIndex, Office.GoToType.Slide,
      (result) => resolve(result.status === Office.AsyncResultStatus.Succeeded)
    );
  });
  if (success) return;
  if (slideId) {
    await PowerPoint.run(async (context) => {
      context.presentation.setSelectedSlides([slideId]);
      await context.sync();
    });
  }
}

// ─────────────────────────────────────────────
//  COMMAND EXECUTION FUNCTIONS
// ─────────────────────────────────────────────
export async function nextSlide(currentIndex: number): Promise<void> {
  if (await isBridgeAvailable()) {
    await fetch(`${BRIDGE_URL}/next`, { method: "POST", signal: AbortSignal.timeout(5000) });
    return;
  }
  // Office.js fallback — goToByIdAsync accepts a 1-based slide number
  await navigateViaOfficeJs("", currentIndex + 1);
}

export async function prevSlide(currentIndex: number): Promise<void> {
  if (await isBridgeAvailable()) {
    await fetch(`${BRIDGE_URL}/prev`, { method: "POST", signal: AbortSignal.timeout(5000) });
    return;
  }
  // Office.js fallback — goToByIdAsync accepts a 1-based slide number
  if (currentIndex > 1) await navigateViaOfficeJs("", currentIndex - 1);
}

export async function firstSlide(): Promise<void> {
  await navigateToSlide("", 1);
}

export async function lastSlide(totalSlides: number): Promise<void> {
  await navigateToSlide("", totalSlides);
}

// ─────────────────────────────────────────────
//  ZOOM — now uses Morph + duplicate slide
// ─────────────────────────────────────────────
// zoomIn and zoomOut take no arguments — the bridge reads view.CurrentShowPosition
// directly from PowerPoint COM, which is always accurate regardless of whether
// the user navigated manually with arrow keys or the add-in navigated.
// We do NOT check zoomSlideMap here; the bridge handles the lookup.
// zone is optional — e.g. "middle-left", "top-right".
// When provided the bridge targets that specific image on the slide.
// When absent the bridge targets the only image (or first if multiple).
export async function zoomIn(zone?: string): Promise<void> {
  if (!(await isBridgeAvailable())) {
    console.warn("[slideService] Zoom requires VSTO bridge — bridge not available");
    return;
  }
  try {
    const body: Record<string, string> = { direction: "in" };
    if (zone) body.zone = zone;

    const resp = await fetch(`${BRIDGE_URL}/zoom`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body),
      signal: AbortSignal.timeout(5000),
    });
    const data = await resp.json();
    if (!data.ok) console.warn("[slideService] zoomIn failed:", data.error);
    else          console.log(`[slideService] zoomIn zone='${zone ?? "any"}' OK`);
  } catch (err) {
    console.warn("[slideService] zoomIn error:", err);
  }
}

export async function zoomOut(): Promise<void> {
  if (!(await isBridgeAvailable())) {
    console.warn("[slideService] Zoom requires VSTO bridge — bridge not available");
    return;
  }
  try {
    const resp = await fetch(`${BRIDGE_URL}/zoom`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ direction: "out" }),
      signal: AbortSignal.timeout(5000),
    });
    const data = await resp.json();
    if (!data.ok) console.warn("[slideService] zoomOut failed:", data.error);
    else          console.log("[slideService] zoomOut: animation started");
  } catch (err) {
    console.warn("[slideService] zoomOut error:", err);
  }
}

export function hasZoomSlide(slideIndex: number): boolean {
  return slideIndex in zoomSlideMap;
}

// ─────────────────────────────────────────────
//  BRIDGE STATUS
// ─────────────────────────────────────────────
export async function getBridgeStatus(): Promise<{
  available: boolean;
  slideshowRunning: boolean;
  currentSlide: number;
  zoomSlidesReady: boolean;
}> {
  const available = await isBridgeAvailable();
  if (!available) return { available: false, slideshowRunning: false, currentSlide: 0, zoomSlidesReady: false };
  try {
    const resp = await fetch(`${BRIDGE_URL}/status`, { signal: AbortSignal.timeout(2000) });
    const data = await resp.json();
    return {
      available: true,
      slideshowRunning: data.slideshowRunning,
      currentSlide: data.currentSlide,
      zoomSlidesReady: data.zoomSlidesReady,
    };
  } catch {
    return { available: false, slideshowRunning: false, currentSlide: 0, zoomSlidesReady: false };
  }
}