/*
 * slideExtractor.js
 * SAFE PowerPoint extractor
 * ✔ No slide empty bug
 * ✔ Correct textbox count
 * ✔ Works Desktop + Web
 * ✔ Office API safe loading
 */

function derivePosition(left, top, width, height) {

  const slideW = 720;
  const slideH = 540;

  const cx = (left + width / 2) / slideW;
  const cy = (top + height / 2) / slideH;

  const zone  = cy < 0.22 ? "top" :
                cy > 0.78 ? "bottom" : "body";

  const horiz =
    cx < 0.35 ? "left" :
    cx > 0.65 ? "right" : "center";

  if (zone === "top")
    return horiz === "center"
      ? "top-center"
      : `top-${horiz}`;

  if (zone === "bottom")
    return horiz === "center"
      ? "bottom"
      : `bottom-${horiz}`;

  return horiz === "center"
    ? "body"
    : `body-${horiz}`;
}

//////////////////////////////////////////////////////////////

export async function extractSlideSchema() {

  return PowerPoint.run(async (context) => {

    //////////////////////////////////////////////////////////
    // ACTIVE SLIDE
    //////////////////////////////////////////////////////////
    const selectedSlides =
      context.presentation.getSelectedSlides();

    selectedSlides.load("items/id");
    await context.sync();

    if (!selectedSlides.items.length)
      throw new Error("No slide selected");

    const slide = selectedSlides.items[0];
    const shapes = slide.shapes;

    //////////////////////////////////////////////////////////
    // SAFE LOAD (IMPORTANT)
    //////////////////////////////////////////////////////////
    shapes.load(
      "items/type," +
      "items/left,items/top," +
      "items/width,items/height," +
      "items/textFrame/hasText"
    );

    await context.sync();

    //////////////////////////////////////////////////////////
    // LOAD TEXT ONLY WHEN SAFE
    //////////////////////////////////////////////////////////
    shapes.items.forEach(shape => {
      if (shape.textFrame &&
          shape.textFrame.hasText) {

        shape.textFrame.textRange.load("text");
      }
    });

    await context.sync();

    //////////////////////////////////////////////////////////
    // EXTRACTION
    //////////////////////////////////////////////////////////

    const elements = [];
    const rawContentArray = [];

    let textboxCount = 0;
    let imageCount = 0;
    let tableCount = 0;
    let slideTitle = "";

    for (const shape of shapes.items) {

      try {

        const position = derivePosition(
          shape.left,
          shape.top,
          shape.width,
          shape.height
        );

        ////////////////////////////////////////////
        // IMAGE
        ////////////////////////////////////////////
        if (shape.type === PowerPoint.ShapeType.picture) {
          imageCount++;

          elements.push({
            type: "image",
            position,
            text: "[image]"
          });

          continue;
        }

        ////////////////////////////////////////////
        // TABLE
        ////////////////////////////////////////////
        if (shape.type === PowerPoint.ShapeType.table) {
          tableCount++;

          elements.push({
            type: "table",
            position,
            text: "[table]"
          });

          continue;
        }

        ////////////////////////////////////////////
        // TEXT
        ////////////////////////////////////////////
        if (shape.textFrame &&
            shape.textFrame.hasText) {

          const text =
            shape.textFrame.textRange.text?.trim();

          if (!text) continue;

          textboxCount++;
          rawContentArray.push(text);

          elements.push({
            type: "textbox",
            position,
            text
          });

          if (!slideTitle &&
              position.startsWith("top"))
            slideTitle = text;
        }

      } catch (e) {
        console.warn("Shape skipped", e);
      }
    }

    //////////////////////////////////////////////////////////
    elements.sort(
      (a,b)=> a.position.localeCompare(b.position)
    );

    //////////////////////////////////////////////////////////
    return {
      textboxCount,
      imageCount,
      tableCount,
      totalElements: elements.length,
      slideTitle:
        slideTitle ||
        rawContentArray[0] ||
        "Untitled Slide",
      elements,
      rawContentArray
    };
  });
}