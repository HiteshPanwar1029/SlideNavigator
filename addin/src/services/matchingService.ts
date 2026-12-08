import { SlideData, MatchResult } from "../types/types";

// ─────────────────────────────────────────────
//  STOP WORDS  (common English words to ignore)
// ─────────────────────────────────────────────
const STOP_WORDS = new Set([
  "a","an","the","and","or","but","in","on","at","to","for","of","with",
  "by","from","is","it","its","be","as","are","was","were","been","have",
  "has","had","do","does","did","will","would","could","should","may","might",
  "this","that","these","those","i","we","you","he","she","they","our","your",
  "my","their","so","if","not","no","yes","up","down","out","about","over",
  "also","just","more","there","when","which","who","what","how","all","any",
  "into","than","then","now","can","get","let","him","her","us","re","ve",
  "ll","s","t","m","d"
]);

// ─────────────────────────────────────────────
//  TEXT UTILITIES
// ─────────────────────────────────────────────

/** Normalize and tokenize text into meaningful terms */
export function tokenize(text: string): string[] {
  return text
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, " ")  // strip punctuation
    .split(/\s+/)
    .filter(w => w.length > 1 && !STOP_WORDS.has(w));
}

/** Porter-lite stemmer (removes common suffixes for better matching) */
function stem(word: string): string {
  if (word.length < 4) return word;
  if (word.endsWith("ing")) return word.slice(0, -3);
  if (word.endsWith("tion")) return word.slice(0, -3);
  if (word.endsWith("tions")) return word.slice(0, -4);
  if (word.endsWith("ness")) return word.slice(0, -4);
  if (word.endsWith("ment")) return word.slice(0, -4);
  if (word.endsWith("ies")) return word.slice(0, -3) + "y";
  if (word.endsWith("es") && word.length > 4) return word.slice(0, -2);
  if (word.endsWith("s") && word.length > 3 && !word.endsWith("ss")) return word.slice(0, -1);
  if (word.endsWith("ed") && word.length > 4) return word.slice(0, -2);
  if (word.endsWith("ly") && word.length > 4) return word.slice(0, -2);
  return word;
}

function stemTokens(tokens: string[]): string[] {
  return tokens.map(stem);
}

// ─────────────────────────────────────────────
//  TF-IDF COMPUTATION
// ─────────────────────────────────────────────

/** Term frequency: count of term / total terms in document */
function computeTF(tokens: string[]): Map<string, number> {
  const counts = new Map<string, number>();
  for (const t of tokens) counts.set(t, (counts.get(t) || 0) + 1);
  const total = tokens.length || 1;
  const tf = new Map<string, number>();
  for (const [term, count] of counts) tf.set(term, count / total);
  return tf;
}

/** Inverse document frequency: log(N / df) */
function computeIDF(slides: SlideData[]): Map<string, number> {
  const df = new Map<string, number>();
  const N = slides.length;

  for (const slide of slides) {
    const terms = new Set(stemTokens(tokenize(slide.fullText)));
    for (const term of terms) df.set(term, (df.get(term) || 0) + 1);
  }

  const idf = new Map<string, number>();
  for (const [term, freq] of df) {
    idf.set(term, Math.log((N + 1) / (freq + 1)) + 1); // +1 smoothing
  }
  return idf;
}

/** Build TF-IDF vector for a single document */
function buildTFIDFVector(text: string, idf: Map<string, number>): Map<string, number> {
  const tokens = stemTokens(tokenize(text));
  const tf = computeTF(tokens);
  const vector = new Map<string, number>();
  for (const [term, tfVal] of tf) {
    const idfVal = idf.get(term) || 0;
    if (idfVal > 0) vector.set(term, tfVal * idfVal);
  }
  return vector;
}

/** Cosine similarity between two TF-IDF vectors */
function cosineSimilarity(a: Map<string, number>, b: Map<string, number>): number {
  let dotProduct = 0;
  let normA = 0;
  let normB = 0;

  for (const [term, valA] of a) {
    const valB = b.get(term) || 0;
    dotProduct += valA * valB;
    normA += valA * valA;
  }
  for (const [, valB] of b) normB += valB * valB;

  if (normA === 0 || normB === 0) return 0;
  return dotProduct / (Math.sqrt(normA) * Math.sqrt(normB));
}

// ─────────────────────────────────────────────
//  MATCHING SERVICE CLASS
// ─────────────────────────────────────────────

export class MatchingService {
  private slides: SlideData[] = [];
  private idf: Map<string, number> = new Map();
  private isReady = false;

  /** Call this once after reading all slides from Office.js */
  buildIndex(slides: SlideData[]): void {
    this.slides = slides;
    this.idf = computeIDF(slides);

    // Pre-compute TF-IDF vector for each slide
    for (const slide of this.slides) {
      slide.tfidfVector = buildTFIDFVector(slide.fullText, this.idf);
    }

    this.isReady = true;
    console.log(
      `[MatchingService] Index built: ${slides.length} slides, ` +
      `${this.idf.size} unique terms`
    );
  }

  /** Find the best matching slide for a piece of spoken text */
  match(spokenText: string, threshold = 0.08): MatchResult {
    if (!this.isReady || this.slides.length === 0) {
      return { slide: null, confidence: 0, matchedTerms: [] };
    }

    const queryVector = buildTFIDFVector(spokenText, this.idf);

    if (queryVector.size === 0) {
      return { slide: null, confidence: 0, matchedTerms: [] };
    }

    let bestSlide: SlideData | null = null;
    let bestScore = 0;

    for (const slide of this.slides) {
      const score = cosineSimilarity(queryVector, slide.tfidfVector);
      if (score > bestScore) {
        bestScore = score;
        bestSlide = slide;
      }
    }

    // Find which terms actually matched (for UI display)
    const matchedTerms: string[] = [];
    if (bestSlide) {
      const queryTerms = new Set(stemTokens(tokenize(spokenText)));
      const slideTerms = new Set(stemTokens(tokenize(bestSlide.fullText)));
      for (const term of queryTerms) {
        if (slideTerms.has(term)) matchedTerms.push(term);
      }
    }

    // Normalize confidence to 0-1 range (cosine sim is already 0-1 but typically low)
    // Rescale: 0.05 → ~0.3, 0.15 → ~0.7, 0.25+ → ~0.9+
    const normalizedConfidence = bestScore > 0
      ? Math.min(1, bestScore * 5)
      : 0;

    if (normalizedConfidence < threshold) {
      return { slide: null, confidence: normalizedConfidence, matchedTerms: [] };
    }

    return {
      slide: bestScore > 0 ? bestSlide : null,
      confidence: normalizedConfidence,
      matchedTerms
    };
  }

  getSlideCount(): number {
    return this.slides.length;
  }

  reset(): void {
    this.slides = [];
    this.idf = new Map();
    this.isReady = false;
  }
}

export const matchingService = new MatchingService();
