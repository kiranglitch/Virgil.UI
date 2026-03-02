/*
 * apiClient.js
 *
 * Two functions:
 *   processSlide(schema)                       — standard REST (good for testing)
 *   processSlideStream(schema, onEvent, signal) — SSE (live progress in UI)
 *
 * WHY fetch() and NOT EventSource for SSE:
 *   EventSource only supports GET. Our stream endpoint is POST
 *   because we need to send a JSON body (the slide schema).
 *   fetch() + ReadableStream handles POST + streaming perfectly.
 */

const API_BASE = process.env.REACT_APP_API_URL || "http://localhost:5000";

// ── Standard REST call ────────────────────────────────────────────────────
// Blocks until the full pipeline result is ready.
// Use this for testing or automated pipelines.
export async function processSlide(schema) {
  const response = await fetch(`${API_BASE}/api/slides/process`, {
    method:  "POST",
    headers: { "Content-Type": "application/json" },
    body:    JSON.stringify({ schema }),
  });

  if (!response.ok) {
    const err = await response.json().catch(() => ({}));
    throw new Error(err.message || `API error ${response.status}`);
  }

  return response.json();
}

// ── SSE streaming call ────────────────────────────────────────────────────
/**
 * Calls POST /api/slides/process/stream and reads Server-Sent Events
 * as they arrive, calling onEvent for each stage update.
 *
 * SSE wire format from backend:
 *   data: {"event":"stage_start","stage":"llm1","message":"..."}\n\n
 *   data: {"event":"stage_complete","stage":"llm1","data":{...}}\n\n
 *   data: {"event":"complete","stage":"done","data":{ProcessingResponse}}\n\n
 *   data: {"event":"error","stage":"","message":"..."}\n\n
 *
 * @param {object}      schema  - SlideSchema extracted from the slide
 * @param {function}    onEvent - Called with each parsed SSE event object
 * @param {AbortSignal} signal  - Optional signal to cancel mid-stream
 * @returns {Promise<object>}   - Resolves with the full ProcessingResponse
 */
export function processSlideStream(schema, onEvent, signal) {
  return new Promise(async (resolve, reject) => {
    let response;

    // ── 1. Open the POST connection ────────────────────────────────
    try {
      response = await fetch(`${API_BASE}/api/slides/process/stream`, {
        method:  "POST",
        headers: { "Content-Type": "application/json" },
        body:    JSON.stringify({ schema }),
        signal,
      });
    } catch (err) {
      if (err.name === "AbortError") return reject(err);
      return reject(
        new Error(`Cannot reach the Virgil API at ${API_BASE}. Is the backend running?`)
      );
    }

    if (!response.ok) {
      const err = await response.json().catch(() => ({}));
      return reject(new Error(err.message || `API error ${response.status}`));
    }

    // ── 2. Read the SSE stream ─────────────────────────────────────
    const reader  = response.body.getReader();
    const decoder = new TextDecoder("utf-8");
    let   buffer  = "";  // accumulates chunks between double-newlines

    try {
      while (true) {
        const { done, value } = await reader.read();

        if (done) {
          // Stream ended without a "complete" event — unexpected
          return reject(new Error("Stream ended before pipeline completed."));
        }

        // Append decoded bytes to the running buffer
        buffer += decoder.decode(value, { stream: true });

        // SSE events are delimited by \n\n
        // Split, keep the last (possibly incomplete) part in the buffer
        const parts = buffer.split("\n\n");
        buffer = parts.pop(); // save the trailing partial event

        for (const part of parts) {
          const line = part.trim();
          if (!line.startsWith("data:")) continue;

          const jsonStr = line.slice("data:".length).trim();
          if (!jsonStr) continue;

          let evt;
          try {
            evt = JSON.parse(jsonStr);
          } catch {
            console.warn("[Virgil SSE] Could not parse event:", jsonStr);
            continue;
          }

          // Notify the hook for every event (for progress UI updates)
          onEvent(evt);

          if (evt.event === "complete") return resolve(evt.data);
          if (evt.event === "error")    return reject(new Error(evt.message || "Pipeline error"));
        }
      }
    } catch (err) {
      if (err.name === "AbortError") return reject(err);
      return reject(err);
    } finally {
      reader.releaseLock();
    }
  });
}

// ── Health check ──────────────────────────────────────────────────────────
export async function checkApiHealth() {
  try {
    const response = await fetch(`${API_BASE}/api/slides/health`, {
      signal: AbortSignal.timeout(5000),
    });
    return response.ok;
  } catch {
    return false;
  }
}
