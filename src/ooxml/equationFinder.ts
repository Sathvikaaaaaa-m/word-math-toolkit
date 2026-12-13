/*
 * Milestone 2 (Equation Search) — Step 1: prove we can pull equation content
 * out of the document via getOoxml(), since Office.js has no first-class
 * "equation" object (that only exists in the old VBA OMath model).
 *
 * Strategy:
 *  1. Loop over every paragraph in the document.
 *  2. Call paragraph.getOoxml() to get that paragraph's raw WordprocessingML.
 *  3. Regex/parse out any <m:oMath>...</m:oMath> blocks.
 *  4. Pull the plain text runs (<m:t>...</m:t>) out of each block as a
 *     readable approximation of the equation (not full LaTeX yet — that's
 *     a later step once this basic extraction is confirmed working).
 *
 * IMPORTANT: This file is a stub to validate the approach. Run it against
 * a real Word document (with a few equations in it) and console.log the
 * output before building the UI on top of it.
 */

/* global Word */

export interface FoundEquation {
  paragraphIndex: number;
  rawOMath: string; // the full <m:oMath>...</m:oMath> XML, for later re-insertion/highlighting
  approximateText: string; // plain-text runs pulled out of the equation, for search matching
}

/**
 * Scans the whole document body and returns any equations found, paragraph by paragraph.
 */
export async function findAllEquations(): Promise<FoundEquation[]> {
  const results: FoundEquation[] = [];

  await Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items");
    await context.sync();

    // getOoxml() has to be called per-paragraph and synced — batch the requests,
    // then read all the results after one sync to avoid a sync-per-paragraph.
    const ooxmlResults = paragraphs.items.map((p) => p.getOoxml());
    await context.sync();

    ooxmlResults.forEach((ooxmlResult, index) => {
      const xml = ooxmlResult.value;
      const equations = extractOMathBlocks(xml);
      equations.forEach((eq) => {
        results.push({
          paragraphIndex: index,
          rawOMath: eq,
          approximateText: extractPlainTextFromOMath(eq),
        });
      });
    });
  });

  return results;
}

/**
 * Pulls out each <m:oMath>...</m:oMath> block from a chunk of OOXML.
 * Handles the (common) case of one or more equations per paragraph.
 */
function extractOMathBlocks(ooxml: string): string[] {
  const matches = ooxml.match(/<m:oMath[\s\S]*?<\/m:oMath>/g);
  return matches ?? [];
}

/**
 * Given a single <m:oMath> block, pulls out the readable text runs.
 * This is NOT full LaTeX reconstruction — just enough plain text to search on.
 * (Proper LaTeX/UnicodeMath reconstruction from OMML is a later milestone
 * if the search feature needs it — for search-matching, plain text is enough.)
 */
function extractPlainTextFromOMath(oMathBlock: string): string {
  const textMatches = oMathBlock.match(/<m:t[^>]*>([^<]*)<\/m:t>/g) ?? [];
  return textMatches
    .map((t) => t.replace(/<m:t[^>]*>/, "").replace(/<\/m:t>/, ""))
    .join("");
}

/**
 * Selects (jumps the cursor to) the paragraph containing the given equation.
 *
 * Paragraph indexes can go stale if the user edits the document after the last
 * scan, so we rescan first and look for an equation with the same text,
 * picking the one closest to where we last saw it. Returns false if the
 * equation no longer exists.
 */
export async function jumpToEquation(target: FoundEquation): Promise<boolean> {
  const fresh = await findAllEquations();
  const candidates = fresh
    .filter((e) => e.approximateText === target.approximateText)
    .sort(
      (a, b) =>
        Math.abs(a.paragraphIndex - target.paragraphIndex) -
        Math.abs(b.paragraphIndex - target.paragraphIndex)
    );
  if (candidates.length === 0) return false;

  const best = candidates[0];
  await Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items");
    await context.sync();
    paragraphs.items[best.paragraphIndex].select();
    await context.sync();
  });
  return true;
}
