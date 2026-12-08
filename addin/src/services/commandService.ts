// ─────────────────────────────────────────────────────────────────────────────
//  COMMAND SERVICE
//  Detects voice commands from the current speech segment.
//  Returns a CommandMatch (including optional zone) or null.
// ─────────────────────────────────────────────────────────────────────────────

export type CommandAction =
  | "NEXT_SLIDE"
  | "PREV_SLIDE"
  | "FIRST_SLIDE"
  | "LAST_SLIDE"
  | "ZOOM_IN"
  | "ZOOM_OUT"
  | "LOCK_NAV"
  | "UNLOCK_NAV";

export interface CommandMatch {
  action: CommandAction;
  label:  string;
  phrase: string;
  zone?:  string;   // only set for ZOOM_IN, e.g. "middle-left"
}

// ─────────────────────────────────────────────────────────────────────────────
//  COMMAND DEFINITIONS
// ─────────────────────────────────────────────────────────────────────────────
const COMMANDS: Array<{
  action:  CommandAction;
  label:   string;
  phrases: string[];
}> = [
  {
    action: "NEXT_SLIDE",
    label:  "Next Slide",
    phrases: [
      "let's move forward",
      "let's move on",
      "move forward",
      "next please",
    ],
  },
  {
    action: "PREV_SLIDE",
    label:  "Previous Slide",
    phrases: [
      "back to previous",
      "one slide back",
      "go back a slide",
      "go back",
      "let's go back",
    ],
  },
  {
    action: "FIRST_SLIDE",
    label:  "First Slide",
    phrases: [
      "go to the beginning",
      "go to beginning",
      "back to the start",
      "from the top",
      "start over",
    ],
  },
  {
    action: "LAST_SLIDE",
    label:  "Last Slide",
    phrases: [
      "jump to end",
      "go to the end",
      "go to end",
      "final slide",
    ],
  },
  {
    action: "ZOOM_IN",
    label:  "Zoom In",
    phrases: [
      // Generic zoom-in triggers (no zone — single-image slides or user omits zone)
      "if we focus on the given chart",
      "if we focus on the chart",
      "zoom in on the chart",
      "zoom in on the graph",
      "zoom in on the image",
      "zoom in on the picture",
      "focus on the chart",
      "focus on the graph",
      "focus on the image",
      "focus on the picture",
      "let's look closer",
      "look at this closely",
      "let's zoom in",
      "zoom into",
      "zoom in",
      "closer look",
    ],
  },
  {
    action: "ZOOM_OUT",
    label:  "Zoom Out",
    phrases: [
      "back to normal",
      "zoom back out",
      "let's zoom out",
      "reset zoom",
      "zoom out",
    ],
  },
  {
    action: "LOCK_NAV",
    label:  "Lock Navigation",
    phrases: [
      "don't change slides",
      "stop navigation",
      "pause navigation",
      "lock navigation",
      "hold navigation",
    ],
  },
  {
    action: "UNLOCK_NAV",
    label:  "Resume Navigation",
    phrases: [
      "continue navigation",
      "resume navigation",
      "unlock navigation",
      "enable navigation",
      "start navigation",
    ],
  },
];

// ─────────────────────────────────────────────────────────────────────────────
//  ZONE PHRASES
//
//  Maps a 3×3 grid zone name (matching BridgeServer.cs GetZone()) to every
//  natural-language phrase a presenter might say to refer to that position.
//
//  Zone grid:
//    top-left    | top-center    | top-right
//    middle-left | middle-center | middle-right
//    bottom-left | bottom-center | bottom-right
//
//  Phrases are sorted longest-first within each zone so that "bottom left"
//  matches before "left" on the same segment — preventing zone mis-detection.
// ─────────────────────────────────────────────────────────────────────────────
const ZONE_PHRASES: Record<string, string[]> = {
  "top-left": [
    "top left corner", "upper left corner",
    "top left",        "upper left",
    "left side top",
  ],
  "top-center": [
    "top center", "top middle",
    "upper center", "center top",
  ],
  "top-right": [
    "top right corner", "upper right corner",
    "top right",        "upper right",
    "right side top",
  ],
  "middle-left": [
    "left image",   "left picture",  "left chart",
    "left graph",   "left one",      "the left",
    "left side",    "on the left",   "left",
  ],
  "middle-center": [
    "center image", "center chart",  "middle one",
    "the middle",   "the center",    "center",
    "middle",
  ],
  "middle-right": [
    "right image",  "right picture", "right chart",
    "right graph",  "right one",     "the right",
    "right side",   "on the right",  "right",
  ],
  "bottom-left": [
    "bottom left corner", "lower left corner",
    "bottom left",        "lower left",
    "left side bottom",
  ],
  "bottom-center": [
    "bottom center", "bottom middle",
    "lower center",  "center bottom",
  ],
  "bottom-right": [
    "bottom right corner", "lower right corner",
    "bottom right",        "lower right",
    "right side bottom",
  ],
};

// Pre-sorted version: each zone's phrase list ordered longest phrase first,
// so more-specific phrases match before shorter overlapping ones.
const ZONE_PHRASES_SORTED: Array<{ zone: string; phrase: string }> = [];
for (const [zone, phrases] of Object.entries(ZONE_PHRASES)) {
  for (const phrase of phrases) {
    ZONE_PHRASES_SORTED.push({ zone, phrase });
  }
}
ZONE_PHRASES_SORTED.sort((a, b) => b.phrase.length - a.phrase.length);

// ─────────────────────────────────────────────────────────────────────────────
//  TRIGGER WORDS — first word of any command phrase.
//  Used by mightBeCommand() to suppress TF-IDF during interim results.
// ─────────────────────────────────────────────────────────────────────────────
const COMMAND_TRIGGER_WORDS = new Set([
  "back", "closer", "continue", "don't", "enable", "final",
  "focus", "from",  "go",       "hold",  "if",     "jump",
  "let's","lock",  "look",     "move",  "next",   "one",
  "pause","reset", "resume",   "start", "stop",   "unlock",
  "zoom",
]);

function escapeRegex(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

// ─────────────────────────────────────────────────────────────────────────────
//  COMMAND SERVICE
// ─────────────────────────────────────────────────────────────────────────────
export class CommandService {
  /**
   * Checks whether the spoken segment ends with a complete command phrase.
   *
   * Uses an end-anchored, phrase-length-limited window so that:
   *   (a) Stale speech from earlier in the accumulated buffer cannot match.
   *   (b) "next slide" mid-sentence ("as shown on the next slide") is not
   *       confused with an intentional "next slide" command — it must be
   *       the last thing spoken.
   *
   * For ZOOM_IN commands, also calls extractZone() to attach position context.
   */
  detect(segment: string): CommandMatch | null {
    const words = segment.trim().split(/\s+/).filter(Boolean);

    for (const command of COMMANDS) {
      for (const phrase of command.phrases) {
        const phraseWords = phrase.toLowerCase().split(/\s+/);
        const windowSize  = phraseWords.length + 3;
        const tail        = words.slice(-windowSize).join(" ").toLowerCase();

        // End-anchor allows trailing punctuation produced by Web Speech API
        // (e.g. "go back." or "zoom in!").
        const pattern = new RegExp(`\\b${escapeRegex(phrase.toLowerCase())}[\\s.,!?]*$`);

        if (pattern.test(tail)) {
          const match: CommandMatch = {
            action: command.action,
            label:  command.label,
            phrase,
          };

          if (command.action === "ZOOM_IN") {
            const zone = this.extractZone(segment);
            if (zone) match.zone = zone;
          }

          return match;
        }
      }
    }

    // ── Zoom-in with zone qualifier ─────────────────────────────────────────
    // "zoom in on the left", "focus on the right image", etc.
    // These do NOT end with a bare zoom phrase — the zone word comes AFTER it —
    // so the end-anchored loop above never matches them.
    // Detect them separately: if the segment STARTS WITH a zoom trigger AND
    // contains a zone phrase anywhere, treat the whole thing as ZOOM_IN.
    const ZOOM_TRIGGERS = [
      "zoom in", "zoom into", "let's zoom in", "let's zoom into",
      "focus on", "let's focus on", "look at", "let's look at",
      "if we focus on", "closer look at",
    ];
    const segLower = segment.toLowerCase().trim();
    for (const trigger of ZOOM_TRIGGERS) {
      // Segment must START WITH the trigger (optionally preceded by filler words)
      const triggerPattern = new RegExp(`^(okay\\s+|alright\\s+|so\\s+)?${escapeRegex(trigger)}\\b`);
      if (triggerPattern.test(segLower)) {
        const zone = this.extractZone(segment);
        if (zone) {
          return { action: "ZOOM_IN", label: "Zoom In", phrase: trigger, zone };
        }
        // No zone — handled by the standard "zoom in" phrase match above;
        // reaching here means the trigger matched but no zone found, so
        // fall through to let the standard path handle it on next event.
      }
    }

    return null;
  }

  /**
   * Extracts a grid zone ("middle-left", "top-right", etc.) from spoken text.
   *
   * Scans the entire segment (normalised to lower-case) for any zone phrase,
   * testing longer phrases first so "bottom left" matches before "left".
   *
   * Returns the zone string, or null if no zone phrase is found.
   */
  extractZone(segment: string): string | null {
    const text = segment.toLowerCase().trim();
    for (const { zone, phrase } of ZONE_PHRASES_SORTED) {
      // Word-boundary anchored match — avoids "right" matching "copyright"
      const pattern = new RegExp(`\\b${escapeRegex(phrase)}\\b`);
      if (pattern.test(text)) return zone;
    }
    return null;
  }

  /**
   * Returns true if the last spoken word is the opening word of any command
   * phrase — meaning a command is likely still being spoken.
   *
   * Called on interim results only to suppress TF-IDF slide matching until
   * the full command phrase arrives in a final result.
   */
  mightBeCommand(segment: string): boolean {
    const words   = segment.trim().split(/\s+/).filter(Boolean);
    const last    = words[words.length - 1]?.toLowerCase() ?? "";
    const secondL = words[words.length - 2]?.toLowerCase() ?? "";
    return COMMAND_TRIGGER_WORDS.has(last) || COMMAND_TRIGGER_WORDS.has(secondL);
  }

  /** Returns all defined commands for the UI reference card. */
  getAllCommands() {
    return COMMANDS.map(c => ({
      action:        c.action,
      label:         c.label,
      examplePhrase: c.phrases[0],
    }));
  }
}

export const commandService = new CommandService();