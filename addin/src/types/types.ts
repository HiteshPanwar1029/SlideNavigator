export interface SlideData {
  id: string;
  index: number;         // 1-based slide number
  title: string;
  bodyText: string;
  fullText: string;      // title + bodyText combined
  tfidfVector: Map<string, number>;
}

export interface MatchResult {
  slide: SlideData | null;
  confidence: number;    // 0.0 – 1.0
  matchedTerms: string[];
}

export interface SpeechSegment {
  text: string;
  isFinal: boolean;
  timestamp: number;
}

export type AppStatus =
  | "idle"          // Add-in loaded, not started
  | "indexing"      // Reading slides
  | "ready"         // Slides indexed, waiting to start
  | "listening"     // Actively listening
  | "navigating"    // Navigating to a slide
  | "error";        // Something went wrong

export interface NavigationEvent {
  timestamp: number;
  slideIndex: number;
  slideTitle: string;
  triggeredBy: string;  // the speech text that caused navigation
  confidence: number;
}
