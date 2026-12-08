import { SpeechSegment } from "../types/types";

export type SpeechCallback = (segment: SpeechSegment) => void;
export type SpeechErrorCallback = (error: string) => void;

export class SpeechService {
  private recognition: SpeechRecognition | null = null;
  private isListening = false;
  private onSegment: SpeechCallback | null = null;
  private onError: SpeechErrorCallback | null = null;
  private accumulatedText = "";         // Rolling window of recent speech
  private readonly windowWords = 30;   // Keep last ~30 words for matching

  /** Check if Web Speech API is available in this browser */
  static isSupported(): boolean {
    return (
      typeof SpeechRecognition !== "undefined" ||
      typeof webkitSpeechRecognition !== "undefined"
    );
  }

  /**
   * Initialize and start listening.
   * @param language  BCP-47 language tag, e.g. "en-US", "he-IL", "fr-FR"
   * @param onSegment Called with each speech segment (interim and final)
   * @param onError   Called when a speech error occurs
   */
  start(
    language: string,
    onSegment: SpeechCallback,
    onError: SpeechErrorCallback
  ): void {
    if (this.isListening) {
      console.warn("[SpeechService] Already listening");
      return;
    }

    const SpeechRecognitionImpl: SpeechRecognitionStatic | null =
      (typeof SpeechRecognition !== "undefined" ? SpeechRecognition : null) ||
      (typeof webkitSpeechRecognition !== "undefined" ? webkitSpeechRecognition : null);

    if (!SpeechRecognitionImpl) {
      onError("Web Speech API not supported in this browser. Please use Chrome or Edge.");
      return;
    }

    this.onSegment = onSegment;
    this.onError = onError;
    this.accumulatedText = "";

    this.recognition = new SpeechRecognitionImpl();
    this.recognition.continuous = true;        // Keep listening without stop
    this.recognition.interimResults = true;    // Get results as they come in
    this.recognition.lang = language;
    this.recognition.maxAlternatives = 1;

    this.recognition.onresult = (event: SpeechRecognitionEvent) => {
      let interimTranscript = "";
      let finalTranscript = "";

      for (let i = event.resultIndex; i < event.results.length; i++) {
        const result = event.results[i];
        const text = result[0].transcript;
        if (result.isFinal) {
          finalTranscript += text;
        } else {
          interimTranscript += text;
        }
      }

      // Emit interim result for real-time display
      if (interimTranscript) {
        onSegment({
          text: this.accumulatedText + " " + interimTranscript,
          isFinal: false,
          timestamp: Date.now()
        });
      }

      // On final, add to rolling window
      if (finalTranscript) {
        this.accumulatedText = this.trimToWindow(
          this.accumulatedText + " " + finalTranscript
        );
        onSegment({
          text: this.accumulatedText,
          isFinal: true,
          timestamp: Date.now()
        });
      }
    };

    this.recognition.onerror = (event: SpeechRecognitionErrorEvent) => {
      // "no-speech" is not a real error — it fires when there's silence
      if (event.error === "no-speech") return;
      // "aborted" fires when we call stop() intentionally
      if (event.error === "aborted") return;

      console.error("[SpeechService] Error:", event.error);
      onError(`Speech recognition error: ${event.error}`);
    };

    // Auto-restart on end (Web Speech API stops after ~60s of silence on some browsers)
    this.recognition.onend = () => {
      if (this.isListening) {
        console.log("[SpeechService] Recognition ended unexpectedly — restarting...");
        try {
          this.recognition?.start();
        } catch {
          // If it fails to restart, emit error
          onError("Speech recognition stopped unexpectedly. Please restart.");
          this.isListening = false;
        }
      }
    };

    this.recognition.start();
    this.isListening = true;
    console.log(`[SpeechService] Started listening (language: ${language})`);
  }

  /** Stop listening */
  stop(): void {
    if (!this.isListening) return;
    this.isListening = false;
    this.recognition?.stop();
    this.recognition = null;
    this.accumulatedText = "";
    console.log("[SpeechService] Stopped listening");
  }

  /** Clear the rolling text window (e.g. after a successful navigation) */
  clearAccumulatedText(): void {
    this.accumulatedText = "";
  }

  get listening(): boolean {
    return this.isListening;
  }

  /** Keep only the last N words of accumulated text */
  private trimToWindow(text: string): string {
    const words = text.trim().split(/\s+/).filter(Boolean);
    if (words.length > this.windowWords) {
      return words.slice(words.length - this.windowWords).join(" ");
    }
    return words.join(" ");
  }
}

export const speechService = new SpeechService();