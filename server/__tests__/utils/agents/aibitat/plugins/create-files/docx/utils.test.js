/* eslint-env jest */
const { marked } = require("marked");
const { JSDOM } = require("jsdom");
const docx = require("docx");
const {
  htmlToDocxElements,
} = require("../../../../../../../utils/agents/aibitat/plugins/create-files/docx/utils.js");

const libs = { marked, JSDOM, docx };

async function elementsFor(markdown) {
  marked.setOptions({ gfm: true, breaks: true });
  return htmlToDocxElements(marked.parse(markdown), libs, () => {});
}

// The docx Paragraph objects expose their XML tree on `.root`: text lives in
// `w:t` nodes and list numbering in a `w:numPr` properties node.
function paragraphText(paragraph) {
  const texts = [];
  const walk = (node) => {
    if (node == null || typeof node === "string") return;
    if (Array.isArray(node)) {
      node.forEach(walk);
      return;
    }
    if (typeof node !== "object") return;
    if (node.rootKey === "w:t") {
      for (const child of node.root || []) {
        if (typeof child === "string") texts.push(child);
      }
      return;
    }
    if (node.root) walk(node.root);
  };
  walk(paragraph.root);
  return texts.join("");
}

function hasNumbering(paragraph) {
  let found = false;
  const walk = (node) => {
    if (found || node == null || typeof node === "string") return;
    if (Array.isArray(node)) {
      node.forEach(walk);
      return;
    }
    if (typeof node !== "object") return;
    if (node.rootKey === "w:numPr") {
      found = true;
      return;
    }
    if (node.root) walk(node.root);
  };
  walk(paragraph.root);
  return found;
}

function summarize(elements) {
  return elements.map((element) => ({
    text: paragraphText(element),
    numbered: hasNumbering(element),
  }));
}

describe("htmlToDocxElements lists", () => {
  test("code block under a numbered step becomes separate paragraphs", async () => {
    const markdown = [
      "1. Install the dependencies:",
      "",
      "   ```bash",
      "   cd server",
      "   yarn install",
      "   ```",
      "",
      "2. Start the server.",
      "",
    ].join("\n");

    const elements = await elementsFor(markdown);

    expect(summarize(elements)).toEqual([
      { text: "Install the dependencies:", numbered: true },
      { text: "cd server", numbered: false },
      { text: "yarn install", numbered: false },
      // Trailing empty line of the fenced block, as for top-level code.
      { text: " ", numbered: false },
      // Spacer after the code block, as for top-level code.
      { text: "", numbered: false },
      { text: "Start the server.", numbered: true },
    ]);
  });

  test("second step keeps its number after a code block", async () => {
    const markdown = [
      "1. Install the dependencies:",
      "",
      "   ```bash",
      "   cd server",
      "   yarn install",
      "   ```",
      "",
      "2. Start the server.",
      "",
    ].join("\n");

    const elements = await elementsFor(markdown);
    const numbered = summarize(elements).filter((para) => para.numbered);

    expect(numbered.map((para) => para.text)).toEqual([
      "Install the dependencies:",
      "Start the server.",
    ]);
  });

  test("loose multi-paragraph item splits into separate paragraphs", async () => {
    const markdown = [
      "- First paragraph.",
      "",
      "  Second paragraph.",
      "",
      "- Second item.",
      "",
    ].join("\n");

    const elements = await elementsFor(markdown);

    expect(summarize(elements)).toEqual([
      { text: "First paragraph.", numbered: true },
      { text: "Second paragraph.", numbered: false },
      { text: "Second item.", numbered: true },
    ]);
  });

  test("whitespace around paragraphs inside list items creates no empty paragraph", async () => {
    const html =
      "<ul><li>\n  <p>First item.</p>\n</li>\n<li><p>Second item.</p></li></ul>";

    const elements = await htmlToDocxElements(html, libs, () => {});

    expect(summarize(elements)).toEqual([
      { text: "First item.", numbered: true },
      { text: "Second item.", numbered: true },
    ]);
  });

  test("empty fence produces no bullet/numbered paragraph", async () => {
    const markdown = ["1. ```", "   ```", "", "2. Next step.", ""].join("\n");

    const elements = await elementsFor(markdown);

    expect(summarize(elements)).toEqual([
      { text: "Next step.", numbered: true },
    ]);
  });

  test("item with only an unloadable image produces no paragraph", async () => {
    const markdown = [
      "1. ![](data:image/png;base64,AAAA)",
      "",
      "2. Next step.",
      "",
    ].join("\n");

    const elements = await elementsFor(markdown);

    expect(summarize(elements)).toEqual([
      { text: "Next step.", numbered: true },
    ]);
  });

  test("code block outside a list still renders the same way", async () => {
    const markdown = ["```bash", "cd server", "yarn install", "```", ""].join(
      "\n"
    );

    const elements = await elementsFor(markdown);

    expect(summarize(elements)).toEqual([
      { text: "cd server", numbered: false },
      { text: "yarn install", numbered: false },
      { text: " ", numbered: false },
      { text: "", numbered: false },
    ]);
  });
});
