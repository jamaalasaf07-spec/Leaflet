# From Waste Cooking Oil to Biodiesel: outreach leaflet

An A4 landscape, three-column, single-sided leaflet for the SHC4037 *Sustainable Industrial Systems* outreach task (museum audience: general public and students).

| File | What it is |
|---|---|
| `Leaflet.pdf` | **Print this.** Vector PDF, exactly one A4 landscape page. |
| `Leaflet.png` | Preview image (2× resolution) for slides or sharing. |
| `Leaflet@3x.png` | High-resolution image (3369 × 2382 px, about 290 dpi at A4). |
| `Leaflet.pptx` | The same leaflet as an editable PowerPoint slide (A4 landscape). See below. |
| `Biodiesel leaflet.pptx` | The same slide as a plain PowerPoint file: no speaker notes, shapes named the way PowerPoint names them. |
| `Presenter-notes.md` | Introduction, walk-through script, Q&A bank, worked mass balance and sources. |
| `leaflet.html` | The editable source (HTML/CSS with inline SVG graphics). |
| `render.js` | Rebuilds the PDF and PNGs from `leaflet.html` and checks the layout. |
| `make-pptx.js` | Rebuilds `Leaflet.pptx` from `leaflet.html`. |
| `fonts/` | Bricolage Grotesque (headings), SIL Open Font License. |

## Printing
- Print `Leaflet.pdf` in **colour**, on A4, landscape, at **actual size (100%)**.
- The cream background runs to the page edge. Most office printers leave a thin white border; that's fine, because all text sits at least 5 mm inside the page. If your printer warns about margins, choose **Fit to printable area**.
- Heavier paper (120–160 gsm, silk or matt) makes it feel like a real museum leaflet.
- The QR code links to <https://www.recyclenow.com/> (Recycle Now's recycling locator). It was tested and decodes from the PDF even at 100 dpi. Scan the printed copy once with your phone before the presentation.

## Editing and re-rendering
1. Edit the text in `leaflet.html`. Each column is a clearly commented block.
2. Run `node render.js` (needs Node.js and Playwright with Chromium).
3. The script prints how much free space each column has. If a number goes negative, the text no longer fits: shorten it.

The body font is **Inter** (free, <https://rsms.me/inter/>). Install it before re-rendering, or the browser falls back to Arial and line breaks may move.

## Editing in PowerPoint
`Leaflet.pptx` is one A4 landscape slide. Everything on it is a normal PowerPoint object you can click and change: text boxes, boxes, circles, chart bars and the drawings. Only the QR code is a picture.

1. **Install the two fonts before you open it.** Without them PowerPoint swaps in another font and line breaks move.
   - **Inter**: <https://rsms.me/inter/> (Regular and Bold).
   - **Bricolage Grotesque**: <https://fonts.google.com/specimen/Bricolage+Grotesque>. Install the fonts in the download's `static` folder. The one the slide uses is plain Bold (Windows lists it as *Bricolage Grotesque Bold*).
2. **Drawings are groups.** The frying pan, pipeline, icons and molecule diagram are made of simple shapes. Click once to pick the whole drawing and again to pick one part, or open **Home › Arrange › Selection Pane** to see every part by name ("Pan handle", "Oil stream" and so on). To reshape a part, right-click it and choose **Edit Points**.
3. **Headings are a little smaller than in the PDF.** PowerPoint can only use the standard width of Bricolage Grotesque, which is wider than the setting used in the leaflet. Font sizes are rounded to the nearest half point, so a few lines break differently from the PDF.
4. **Three paragraphs keep fixed line breaks** (the Whitechapel fatberg paragraph, the methanol caption and the sources line) so they break exactly as in the PDF. If you rewrite one, delete its line breaks and let PowerPoint wrap it.
5. **Taking it to another computer** (a university PC, say): turn on **File › Options › Save › Embed fonts in the file** before saving. On a Mac it is **PowerPoint › Preferences › Save**.

`make-pptx.js` rebuilds the file from `leaflet.html` with `node make-pptx.js` (needs `npm install pptxgenjs sharp` and Playwright). Changes made in PowerPoint do not flow back into `leaflet.html`, so pick one of the two to edit.

## Design in one paragraph
The page is a journey from **pan to pump**. A frying pan pours oil into a pipeline that runs across the top, past three numbered stops: **the problem**, **the science** and **the impact**. It ends in a green fuel droplet. Amber always means oil, waste or "worse"; green always means fuel, recycling or "better". Charts use direct labels, so there are no legends to decode. Every statistic is footnoted to a primary source, and SDG badges link each section to the UN Sustainable Development Goals (3, 6, 7, 12, 13). All the graphics, the frying pan included, were drawn for this leaflet from simple vector shapes: there are no stock images or clip art.
