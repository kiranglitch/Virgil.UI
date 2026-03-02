/*
 * useSlideProcessor.js
 *
 * Single hook that owns all state for the Virgil panel:
 *   - Slide extraction via Office JS
 *   - SSE streaming with live pipeline event handling
 *   - Results / error state management
 *
 * Components are purely presentational — all logic lives here.
 *
 * Stages:
 *   "idle"        → waiting for user action
 *   "extracting"  → reading slide content via Office JS
 *   "processing"  → streaming through the AI pipeline
 *   "results"     → suggestions ready
 *   "error"       → something failed
 */

import { useState, useCallback, useRef } from "react";
import { extractSlideSchema }            from "../utils/slideExtractor";
import { processSlideStream }            from "../utils/apiClient";

// ── Initial live progress state ───────────────────────────────────────────
const INITIAL_PROGRESS = {
  schemaFilter: "idle",   // "idle" | "running" | "done"
  llm1:         "idle",
  llm2:         "idle",
  llm3:         "idle",
  message:      "",
  llm1Data:     null,     // { summary, intent, keyPoints } once LLM1 completes
  llm2Data:     null,     // { templates: string[] } once LLM2 completes
};

export function useSlideProcessor() {
  const [stage,        setStage]        = useState("idle");
  const [results,      setResults]      = useState(null);
  const [error,        setError]        = useState(null);
  const [liveProgress, setLiveProgress] = useState(INITIAL_PROGRESS);

  // AbortController ref — lets us cancel the in-flight SSE stream
  const abortRef = useRef(null);

  // ── SSE event handler ─────────────────────────────────────────────────
  // Called on every event from the backend while the stream is open.
  // Updates the stage row statuses and stores any useful data from the event.
  const handlePipelineEvent = useCallback((evt) => {
    const { event, stage: s, message, data } = evt;

    setLiveProgress((prev) => {
      const next = { ...prev, message };

      if (event === "stage_start") {
        if (s === "schema_filter") next.schemaFilter = "running";
        if (s === "llm1")          next.llm1         = "running";
        if (s === "llm2")          next.llm2         = "running";
        if (s === "llm3")          next.llm3         = "running";
      }

      if (event === "stage_complete") {
        if (s === "schema_filter") {
          next.schemaFilter = "done";
        }
        if (s === "llm1") {
          next.llm1     = "done";
          next.llm1Data = data
            ? { summary: data.summary, intent: data.intent, keyPoints: data.keyPoints }
            : null;
        }
        if (s === "llm2") {
          next.llm2     = "done";
          next.llm2Data = data ? { templates: data.templates } : null;
        }
        if (s === "llm3") {
          next.llm3 = "done";
        }
      }

      return next;
    });
  }, []);

  // ── Analyse — main action ─────────────────────────────────────────────
  const analyse = useCallback(async () => {
    // Cancel any in-flight request before starting fresh
    abortRef.current?.abort();
    const controller  = new AbortController();
    abortRef.current  = controller;

    setStage("extracting");
    setError(null);
    setResults(null);
    setLiveProgress(INITIAL_PROGRESS);

    // Step 1: Extract slide schema via Office JS
    let schema;
    try {
      schema = await extractSlideSchema();
    } catch (err) {
      setError(err.message || "Could not read slide content.");
      setStage("error");
      return;
    }

    // Step 2: Stream through the AI pipeline
    setStage("processing");
    try {
      const response = await processSlideStream(
        schema,
        handlePipelineEvent,
        controller.signal
      );
      setResults(response);
      setStage("results");
    } catch (err) {
      if (err.name === "AbortError") {
        // User cancelled — return to idle cleanly
        setStage("idle");
        setLiveProgress(INITIAL_PROGRESS);
      } else {
        setError(err.message || "Analysis failed. Please try again.");
        setStage("error");
      }
    }
  }, [handlePipelineEvent]);

  // ── Cancel mid-stream ─────────────────────────────────────────────────
  const cancel = useCallback(() => {
    abortRef.current?.abort();
  }, []);

  // ── Reset to idle ─────────────────────────────────────────────────────
  const reset = useCallback(() => {
    abortRef.current?.abort();
    setStage("idle");
    setResults(null);
    setError(null);
    setLiveProgress(INITIAL_PROGRESS);
  }, []);

  return {
    stage,
    results,
    error,
    liveProgress,
    analyse,
    cancel,
    reset,
  };
}
