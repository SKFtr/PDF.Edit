# PDF Studio Pro — Client-Side Web PDF Editor (EN & বাংলা)

A complete browser-based PDF editing suite built with modular HTML5, CSS3, and Vanilla JavaScript (`PDF.js`, `pdf-lib`, and `docx`).

## Included Files
- `index.html` — Application layout, toolbars, canvas workspace, and modals
- `style.css` — Dark-slate responsive studio UI stylesheet
- `script.js` — Full PDF viewing, manipulation, conversion, and Bengali/English annotation engine

## Implemented Functions
1. **PDF View**: Multi-page rendering, zoom controls, page navigation, and sidebar thumbnails.
2. **Merge**: Combine 2+ PDF files in any custom order and open in the editor or download directly.
3. **Organize (Remove Pages)**: Delete individual pages from the sidebar or reorder/rotate/remove pages in the Organize Pages modal.
4. **JPEG, JPG, PNG to PDF**: Convert multiple images into A4 Portrait, A4 Landscape, or exact-fit PDF pages with configurable margins.
5. **PDF to Word**: Extract text lines into a real `.docx` Microsoft Word file (supports English & Bengali fonts, plus automatic page-image fallback for scanned PDFs).
6. **Sign (Input Picture / Draw)**: Upload a signature image with automatic white-background removal (transparency) or draw a signature on the built-in pad, then drag and resize it anywhere on the PDF.
7. **Input Text (Bengali & English)**: Directly type Unicode বাংলা (`Noto Sans Bengali`, `Hind Siliguri`) and English text boxes anywhere on the page, with quick Bengali snippets and high-DPI rendering that preserves Bengali conjuncts (`যুক্তবর্ণ`).
8. **Color (Pencil, Highlighter & Symbols)**: Freehand drawing with color picker, brush thickness, translucent highlighter mode, and colored symbol stamps (`✓`, `✗`, `★`, `⚠`, `➜`, `৳`, etc.).
9. **Crop & Rotate PDF**: Interactive drag-to-crop box (`CropBox`/`MediaBox`) and 90° left/right page rotation.

## How to Run
1. Extract the ZIP archive into a folder.
2. Open `index.html` in any modern web browser (Chrome, Edge, Firefox, Safari) with an internet connection (for CDN libraries & Google Fonts), or serve locally via:
   ```bash
   python -m http.server 8000
   ```
   and visit `http://localhost:8000`.
