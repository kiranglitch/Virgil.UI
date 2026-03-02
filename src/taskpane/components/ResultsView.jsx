/*
 * ResultsView.jsx
 *
 * Displays the 3 layout suggestions returned by the pipeline.
 * Each card shows template name, AI reasoning, confidence, and content preview.
 * "Apply Layout" writes the mapped content back to the slide via Office JS.
 */

import React, { useState } from "react";

// ── Apply layout to active slide ──────────────────────────────────────────
// Maps content sequentially to text shapes in reading order (top→bottom).
// This is a best-effort approach; full layout rebuild requires the Open XML SDK.
async function applyLayout(suggestion) {
  return PowerPoint.run(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items");
    await context.sync();

    if (!slides.items.length) throw new Error("No slides found.");

    // Work on the first (active) slide
    const slide  = slides.items[0];
    const shapes = slide.shapes;
    shapes.load("items/shapeType,items/top,items/left,items/textFrame/text");
    await context.sync();

    // Only work with text shapes, sorted top-to-bottom (reading order)
    const textShapes = shapes.items
      .filter(
        (s) =>
          s.shapeType === PowerPoint.ShapeType.textBox ||
          s.shapeType === PowerPoint.ShapeType.placeholder
      )
      .sort((a, b) => a.top - b.top || a.left - b.left);

    const mappings = suggestion.contentMappings || [];

    for (let i = 0; i < Math.min(textShapes.length, mappings.length); i++) {
      if (mappings[i]?.content) {
        try {
          textShapes[i].textFrame.text = mappings[i].content;
        } catch {
          // Shape may be locked or non-editable; skip
        }
      }
    }

    await context.sync();
  });
}

// ── Confidence bar ────────────────────────────────────────────────────────
function ConfidenceBar({ value }) {
  const pct = Math.round(Math.max(0, Math.min(1, value || 0)) * 100);
  const cls  = pct >= 75 ? "high" : pct >= 50 ? "med" : "low";
  return (
    <div className="conf">
      <div className="conf__track">
        <div className={`conf__fill conf__fill--${cls}`} style={{ width: `${pct}%` }} />
      </div>
      <span className="conf__pct">{pct}%</span>
    </div>
  );
}

// ── Single suggestion card ────────────────────────────────────────────────
function SuggestionCard({ suggestion, rank }) {
  const [applying, setApplying] = useState(false);
  const [applied,  setApplied]  = useState(false);
  const [applyErr, setApplyErr] = useState(null);
  const [expanded, setExpanded] = useState(rank === 0);

  const handleApply = async () => {
    setApplying(true);
    setApplyErr(null);
    try {
      await applyLayout(suggestion);
      setApplied(true);
    } catch (err) {
      setApplyErr(err.message || "Failed to apply layout.");
    } finally {
      setApplying(false);
    }
  };

  return (
    <div className={`lcard ${rank === 0 ? "lcard--top" : ""}`}>
      {/* ── Card header — clickable to expand/collapse ── */}
      <div
        className="lcard__head"
        onClick={() => setExpanded((v) => !v)}
        role="button"
        tabIndex={0}
        onKeyDown={(e) => e.key === "Enter" && setExpanded((v) => !v)}
        aria-expanded={expanded}
      >
        <div className="lcard__head-left">
          <span
            className="lcard__swatch"
            style={{ background: suggestion.thumbnailColor || "#333" }}
            aria-hidden="true"
          />
          <div>
            <div className="lcard__name">
              {rank === 0 && <span className="lcard__badge">Best</span>}
              {suggestion.templateName}
            </div>
            <div className="lcard__cat">{suggestion.category}</div>
          </div>
        </div>
        <span className="lcard__chev" aria-hidden="true">
          {expanded ? "▲" : "▼"}
        </span>
      </div>

      {/* ── Confidence bar — always visible ── */}
      <div className="lcard__conf">
        <ConfidenceBar value={suggestion.confidence} />
        <span className="lcard__match">match</span>
      </div>

      {/* ── Expandable body ── */}
      {expanded && (
        <div className="lcard__body">
          <p className="lcard__reason">{suggestion.reason}</p>

          {suggestion.contentMappings?.length > 0 && (
            <div className="lcard__mappings">
              <div className="lcard__mappings-title">Content Preview</div>
              {suggestion.contentMappings.map((m) => (
                <div key={m.slotId} className="mapping-row">
                  <span className="mapping-row__slot">{m.slotName || m.slotId}</span>
                  <span className="mapping-row__content">
                    {m.content?.length > 90
                      ? m.content.slice(0, 90) + "…"
                      : m.content}
                  </span>
                </div>
              ))}
            </div>
          )}

          {applyErr && <div className="lcard__err">{applyErr}</div>}

          <button
            className={`btn ${applied ? "btn--success" : "btn--primary"} btn--full`}
            onClick={handleApply}
            disabled={applying || applied}
          >
            {applying ? "Applying…" : applied ? "✓ Applied!" : "Apply Layout"}
          </button>
        </div>
      )}
    </div>
  );
}

// ── Main component ────────────────────────────────────────────────────────
export default function ResultsView({ results, onReset }) {
  const { slideSummary, slideIntent, suggestions = [], metrics } = results;

  return (
    <div className="results">
      {/* ── Slide summary ── */}
      <div className="summary card">
        <div className="summary__row">
          <span className="summary__lbl">Summary</span>
          <span className="summary__val">{slideSummary}</span>
        </div>
        <div className="summary__row">
          <span className="summary__lbl">Intent</span>
          <span className="summary__val summary__intent">{slideIntent}</span>
        </div>
        {metrics && (
          <div className="summary__row">
            <span className="summary__lbl">Time</span>
            <span className="summary__val">{(metrics.totalMs / 1000).toFixed(1)}s</span>
          </div>
        )}
      </div>

      {/* ── Section title ── */}
      <div className="label">{suggestions.length} Layout Suggestions</div>

      {/* ── Suggestion cards ── */}
      <div className="results__cards">
        {suggestions.map((s, i) => (
          <SuggestionCard key={s.templateId} suggestion={s} rank={i} />
        ))}
      </div>

      <button className="btn btn--ghost btn--full" onClick={onReset}>
        ← Analyse Another Slide
      </button>
    </div>
  );
}
