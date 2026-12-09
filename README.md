# PDF Studio Pro v5 — Complete Client-Side Web PDF Editor (EN & বাংলা)

100% client-side HTML/CSS/JS PDF Editor ready for local browser use or **GitHub Pages** deployment.

## What's Fixed in v5
1. **True Slim Normal Font Weight (Zero Bold Vibe)**:
   - English, digits, and standard punctuation now export as **100% Native PDF Vector Fonts** (`StandardFonts.Helvetica` / `TimesRoman` / `Courier` via `pdfPage.drawText`), giving the exact slender vector stroke appearance of real PDF text with zero PNG alpha thickening.
   - Bengali (`বাংলা`) and mixed-script text use light-calibrated (`300`) strokes with sRGB edge-gamma compensation (`gamma 1.44–1.58`) and `-webkit-font-smoothing: antialiased` on screen, plus an **Extra-Slim Light (300)** option in the right sidebar.
2. **100% Non-Destructive Page Rotation, Full Undo Stack, Reset Doc & Always-Live Eraser**:
   - Rotating pages (`⟲` / `⟳` / Rotate All) no longer flattens or locks your text or drawings into the PDF binary. All edits rotate smoothly in-place and stay **100% live, editable, erasable, clearable, and undoable**.
   - Added a multi-step **Undo** stack (tracks edits, erasures, page clears, rotations, crops, and page moves) and a **`↺ Reset Doc`** button that restores the entire document and rotations back to the original opened PDF.

## Included Files
- `index.html`
- `style.css`
- `script.js`
- `README.md`
