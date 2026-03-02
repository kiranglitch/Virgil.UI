/*
 * slideExtractor.js
 *
 * Reads the active PowerPoint slide using the Office JS API and returns
 * a SlideSchema object that the backend pipeline understands.
 *
 * Position labels are derived from normalised coordinates so the LLM
 * receives semantic hints ("top-center", "body-left") rather than raw
 * pixel values, which it cannot interpret.
 */

// ── Derive a readable position label from shape coordinates ───────────────
// Coordinate space is in Office JS points (already converted from EMU).
// Standard slide: 720pt wide × 540pt tall.
function derivePosition(left, top, width, height, slideW, slideH) {
  const cx = (left + width  / 2) / slideW;  // 0→1 normalised center x
  const cy = (top  + height / 2) / slideH;  // 0→1 normalised center y

  const zone  = cy < 0.22 ? "top" : cy > 0.78 ? "bottom" : "body";
  const horiz = cx < 0.35 ? "left" : cx > 0.65 ? "right" : "center";

  if (zone === "top")    return horiz === "center" ? "top-center" : `top-${horiz}`;
  if (zone === "bottom") return horiz === "center" ? "bottom"     : `bottom-${horiz}`;
  return horiz === "center" ? "body" : `body-${horiz}`;
}

// ── Main extractor ─────────────────────────────────────────────────────────
export async function extractSlideSchema() {
  return new Promise((resolve, reject) => {
    // Step 1: Get the selected slide range so we know which slide to read
    Office.context.document.getSelectedDataAsync(
      Office.CoercionType.SlideRange,
      async (slideResult) => {
        if (slideResult.status !== Office.AsyncResultStatus.Succeeded) {
          return reject(new Error("Could not read the active slide."));
        }

        try {
          await PowerPoint.run(async (context) => {
            const slides = context.presentation.slides;
            slides.load("items");
            await context.sync();

            if (!slides.items.length) {
              return reject(new Error("No slides found in the presentation."));
            }

            // Resolve the slide index from the selection result
            const selectedIndex = slideResult.value?.slides?.[0]?.index ?? 1;
            const idx    = Math.max(0, Math.min(selectedIndex - 1, slides.items.length - 1));
            const slide  = slides.items[idx];
            const shapes = slide.shapes;

            shapes.load(
              "items/name,items/shapeType," +
              "items/left,items/top,items/width,items/height," +
              "items/textFrame/text"
            );
            await context.sync();

            // Standard slide dimensions in points (10in × 7.5in at 72dpi)
            const slideW = 720;
            const slideH = 540;

            const elements      = [];
            const rawContentArr = [];
            let textboxCount = 0;
            let imageCount   = 0;
            let tableCount   = 0;
            let slideTitle   = "";

            for (const shape of shapes.items) {
              const { shapeType, left, top, width, height } = shape;
              const position = derivePosition(left, top, width, height, slideW, slideH);

              if (
                shapeType === PowerPoint.ShapeType.textBox ||
                shapeType === PowerPoint.ShapeType.placeholder
              ) {
                const text = (shape.textFrame?.text ?? "").trim();
                if (!text) continue; // skip empty boxes

                textboxCount++;
                elements.push({ type: "textbox", position, text, left, top, width, height });
                rawContentArr.push(text);

                // First top-positioned text is likely the slide title
                if (!slideTitle && position.startsWith("top")) slideTitle = text;

              } else if (
                shapeType === PowerPoint.ShapeType.picture ||
                shapeType === PowerPoint.ShapeType.freeform
              ) {
                imageCount++;
                elements.push({ type: "image", position, text: "[image]", left, top, width, height });

              } else if (shapeType === PowerPoint.ShapeType.table) {
                tableCount++;
                elements.push({ type: "table", position, text: "[table]", left, top, width, height });
              }
            }

            // Sort top-to-bottom, left-to-right (reading order)
            elements.sort((a, b) => a.top - b.top || a.left - b.left);

            resolve({
              textboxCount,
              imageCount,
              tableCount,
              totalElements: elements.length,
              slideTitle:    slideTitle || rawContentArr[0] || "Untitled Slide",
              elements,
              rawContentArray: rawContentArr,
            });
          });
        } catch (err) {
          reject(new Error(`Slide extraction failed: ${err.message}`));
        }
      }
    );
  });
}
