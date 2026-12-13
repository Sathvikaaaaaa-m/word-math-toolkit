/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office */

import type { FoundEquation } from "../ooxml/equationFinder";
import { findAllEquations, jumpToEquation } from "../ooxml/equationFinder";
import { matchEquations } from "../search/searchUtils";

let allEquations: FoundEquation[] = [];

Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    document.getElementById("sideload-msg")!.style.display = "none";
    document.getElementById("app-body")!.style.display = "flex";

    const searchBox = document.getElementById("search-box") as HTMLInputElement;
    let timer: number | undefined;
    searchBox.addEventListener("input", () => {
      window.clearTimeout(timer);
      timer = window.setTimeout(render, 150); // small debounce so we don't re-render on every keystroke
    });
    document.getElementById("refresh")!.addEventListener("click", scan);

    scan();
  }
});

/** Reads every equation from the document, then redraws the list. */
async function scan() {
  setStatus("Scanning document...");
  try {
    allEquations = await findAllEquations();
    render();
  } catch (error) {
    setStatus(`Error while scanning: ${error}`);
    console.error(error);
  }
}

/** Filters the cached equations by the search box and redraws the result list. */
function render() {
  const query = (document.getElementById("search-box") as HTMLInputElement).value;
  const list = document.getElementById("results")!;
  list.textContent = ""; // clear

  if (allEquations.length === 0) {
    setStatus("No equations found in this document.");
    return;
  }

  const matches = matchEquations(allEquations, query);
  setStatus(
    query.trim() === ""
      ? `${allEquations.length} equations`
      : `${matches.length} of ${allEquations.length} equations match`
  );

  matches.forEach((eq) => {
    const li = document.createElement("li");
    li.tabIndex = 0;

    // textContent (never innerHTML): this text comes from the document, so treat it as untrusted.
    const para = document.createElement("span");
    para.className = "para";
    para.textContent = `Paragraph ${eq.paragraphIndex + 1}`;
    const text = document.createElement("span");
    text.textContent = eq.approximateText || "(no plain text)";
    li.append(para, text);

    const go = () => onResultClick(eq);
    li.addEventListener("click", go);
    li.addEventListener("keydown", (e) => {
      if (e.key === "Enter") go();
    });
    list.appendChild(li);
  });
}

async function onResultClick(eq: FoundEquation) {
  try {
    const found = await jumpToEquation(eq);
    if (!found) {
      setStatus("That equation changed or was removed. Refreshing...");
      await scan();
    }
  } catch (error) {
    setStatus(`Error while jumping: ${error}`);
    console.error(error);
  }
}

function setStatus(message: string) {
  document.getElementById("status")!.textContent = message;
}
