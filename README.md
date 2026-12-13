# Word Math Toolkit

A Microsoft Word add-in (task pane) that fills gaps in Word's math-equation tooling. It runs entirely client-side with no backend.

## Status

| Feature | Status |
|---|---|
| **Equation Search**: search inside equations, jump to a match | Done |
| **Bulk LaTeX Import**: paste LaTeX, get real Word equations | Next phase (not started) |

## Equation Search

Word's Ctrl+F skips the contents of equations. This add-in scans the document and lists every equation in a side panel.

- Filters the list live as you type (`x^2`, `a/b`, `\pi`, `e^{i\pi}`).
- Click a result (or press Enter) to jump to that equation's paragraph.
- **Refresh** rescans after you edit the document.

**How it works:** Office.js has no equation object, so the add-in reads each paragraph's raw XML with `getOoxml()`, pulls out the `<m:oMath>` blocks, and flattens them to plain text. Both that text and your query are normalized before matching.

**Known limits:**
- Matching is on flattened text: `x^2` is stored as `x2`, so short queries can match more than you expect.
- Structure symbols (integral, sum, square root) aren't in the text and can't be searched.
- Jumping selects the whole paragraph, not just the equation.

## Coming next: Bulk LaTeX Import

Paste a block of text containing LaTeX (`$...$`, `$$...$$`, `\[...\]`) and convert every region into a native Word equation in place.

## Run it

Requires desktop Word with a Microsoft 365 account, and Node.js 22.15 or newer.

```bash
npm install
npm start
```

Word opens with the add-in sideloaded. If the panel doesn't appear on its own, use Home > **Show Taskpane**. Keep the terminal open while using it.

## Project layout

```
src/
  taskpane/    task pane UI (taskpane.html, word.ts)
  ooxml/       reads equations from the document, jumps to them
  search/      text normalization and matching
manifest.xml   tells Word about the add-in
```

## Tech

Office.js, TypeScript, webpack, plain HTML/CSS. Scaffolded from Microsoft's official Office Add-in task pane template.
