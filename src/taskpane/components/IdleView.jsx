/*
 * IdleView.jsx
 * Shown when the add-in first opens and after a reset.
 * Explains the workflow and has the main "Analyse Slide" CTA.
 */

import React from "react";

export default function IdleView({ onAnalyse }) {
  return (
    <div className="idle">
      <div className="idle__hero">
        <div className="idle__icon">◈</div>
        <h2 className="idle__title">AI Layout Advisor</h2>
        <p className="idle__sub">
          Virgil reads your slide content and recommends the layouts that
          fit your message best.
        </p>
      </div>

      <ol className="idle__steps">
        <li>
          <span className="idle__step-num">1</span>
          <span>Open the slide you want to improve</span>
        </li>
        <li>
          <span className="idle__step-num">2</span>
          <span>Click <strong>Analyse Slide</strong> below</span>
        </li>
        <li>
          <span className="idle__step-num">3</span>
          <span>Pick a suggested layout and apply it</span>
        </li>
      </ol>

      <p className="idle__note">
        Analysis takes 30–90 seconds with a local AI model. You can cancel any time.
      </p>

      <button className="btn btn--primary btn--full" onClick={onAnalyse}>
        Analyse Slide
      </button>
    </div>
  );
}
