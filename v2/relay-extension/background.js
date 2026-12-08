// ─────────────────────────────────────────────────────────────────────────────
//  background.js — SlideNavigator AI Relay Extension service worker
//
//  ROLE:
//    This service worker is the thin bridge between the Office.js add-in
//    (a web page in Edge WebView2) and the SlideNavigatorHost.exe native process.
//
//    Flow for every command:
//      1. add-in calls chrome.runtime.sendMessage(EXTENSION_ID, { type: "nativeCommand", command: {...} })
//      2. This service worker's onMessageExternal listener fires
//      3. It calls chrome.runtime.sendNativeMessage("com.slidenavigator.host", command)
//      4. SlideNavigatorHost.exe processes the command over stdin/stdout
//      5. Response is returned back to the add-in via the sendResponse callback
//
//    Flow for push events:
//      1. Every POLL_INTERVAL_MS, this worker sends a { type: "poll" } command
//         to the native host asking for any pending events
//      2. The host returns { ok: true, events: [ { type: "slideChanged", ... } ] }
//      3. This worker pushes each event to the add-in via chrome.runtime.sendMessage
//         to all known add-in origins
//
//  SECURITY:
//    Only messages from origins listed in manifest.json "externally_connectable"
//    are accepted.  All other callers are silently ignored.
// ─────────────────────────────────────────────────────────────────────────────

const NATIVE_HOST_NAME = "com.slidenavigator.host";
const POLL_INTERVAL_MS = 250; // How often to poll for push events (slide changes)

// Origins of the Office.js add-in that are allowed to send commands.
// This matches the "externally_connectable" → "matches" in manifest.json.
const ALLOWED_ORIGINS = [
  "https://localhost:3000",
  "https://slidenavigatorai.com",
];

// ── Command relay ─────────────────────────────────────────────────────────────

chrome.runtime.onMessageExternal.addListener(
  (message, sender, sendResponse) => {
    // Validate origin
    const origin = sender.origin ?? sender.url ?? "";
    const allowed = ALLOWED_ORIGINS.some(o => origin.startsWith(o));
    if (!allowed) {
      console.warn("[relay] Rejected message from disallowed origin:", origin);
      return false; // don't keep the channel open
    }

    if (message?.type !== "nativeCommand" || !message.command) {
      sendResponse({ ok: false, error: "Invalid relay message format" });
      return false;
    }

    // Forward to native host and relay the response back
    // Return true to keep the message channel open for the async response
    chrome.runtime.sendNativeMessage(
      NATIVE_HOST_NAME,
      message.command,
      (response) => {
        if (chrome.runtime.lastError) {
          sendResponse({
            ok: false,
            error: chrome.runtime.lastError.message ?? "Native messaging error",
          });
          return;
        }
        sendResponse(response);
      }
    );

    return true; // CRITICAL: return true to keep the sendResponse channel open
  }
);

// ── Push event polling ────────────────────────────────────────────────────────
//
// The Native Messaging protocol is strictly request/response — the host cannot
// push messages to the extension unprompted.  We simulate push by polling.
//
// The host responds to { type: "poll" } with:
//   { ok: true, events: [ { type: "slideChanged", slideIndex: 3, totalSlides: 10 }, ... ] }

let _pollTimer = null;
let _addInTabId = null; // Tab that hosts the add-in, for targeted push delivery

function startPolling() {
  if (_pollTimer !== null) return;
  _pollTimer = setInterval(pollForEvents, POLL_INTERVAL_MS);
}

function stopPolling() {
  if (_pollTimer !== null) {
    clearInterval(_pollTimer);
    _pollTimer = null;
  }
}

async function pollForEvents() {
  try {
    const response = await sendNativeAsync({ type: "poll" });
    if (!response?.ok || !Array.isArray(response.events)) return;

    for (const event of response.events) {
      // Broadcast each event to all connected add-in origins
      broadcastToAddIn(event);
    }
  } catch {
    // Native host not running — stop polling until next command succeeds
    stopPolling();
  }
}

function broadcastToAddIn(event) {
  for (const origin of ALLOWED_ORIGINS) {
    // chrome.tabs.sendMessage would target a specific tab.
    // For simplicity we use onMessageExternal in reverse by sending to all
    // frames that are connected via externally_connectable.
    // In practice the add-in's setupPushListener() handles this.
    chrome.runtime.sendMessage(event).catch(() => {
      // The add-in window may be closed — ignore
    });
  }
}

// ── Helper: promisified sendNativeMessage ────────────────────────────────────

function sendNativeAsync(command) {
  return new Promise((resolve, reject) => {
    chrome.runtime.sendNativeMessage(NATIVE_HOST_NAME, command, (response) => {
      if (chrome.runtime.lastError) {
        reject(new Error(chrome.runtime.lastError.message));
        return;
      }
      resolve(response);
    });
  });
}

// ── Lifecycle ─────────────────────────────────────────────────────────────────

// Start polling when the service worker wakes up
startPolling();

// Service workers can be terminated by the browser when idle.
// The polling timer being set keeps it alive, but as a safety net we
// also respond to any incoming external message to re-arm the poll.
chrome.runtime.onStartup.addListener(startPolling);
chrome.runtime.onInstalled.addListener(startPolling);
