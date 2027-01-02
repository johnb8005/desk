// Letter stores a document as HTML. These helpers clean HTML coming from
// anywhere (paste, .docx/.md import, old documents saved as Markdown) into
// the small subset the editor and the exporters understand, and convert to
// and from Markdown.

import { marked } from "marked";
import { LIST_STYLE_CSS, isListStyle } from "./listStyles";
import TurndownService from "turndown";
import { gfm } from "turndown-plugin-gfm";
import type { PageSetup } from "../types";
import {
  cssFontFamily,
  pageCss,
  textWidth,
  withPageDefaults,
} from "./pageSetup";

/** Elements that start their own line (everything else is inline). */
export const BLOCK_TAGS = new Set([
  "P",
  "DIV",
  "H1",
  "H2",
  "H3",
  "H4",
  "H5",
  "H6",
  "UL",
  "OL",
  "LI",
  "BLOCKQUOTE",
  "PRE",
  "HR",
  "TABLE",
  "THEAD",
  "TBODY",
  "TFOOT",
  "TR",
  "TD",
  "TH",
  "COLGROUP",
  "COL",
]);

/** Inline styles the editor produces and the exporters understand. */
const ALLOWED_STYLES = new Set([
  "color",
  "background-color",
  "font-weight",
  "font-style",
  // Capitals a Word style sets (w:caps, w:smallCaps)
  "text-transform",
  "font-variant",
  "font-variant-caps",
  "text-decoration",
  "text-decoration-line",
  "font-size",
  "font-family",
  "text-align",
  "line-height",
  // Word's own line spacing for a paragraph from a .docx ("276 auto")
  "--word-line",
  "--word-hanging",
  // A Word list number's own look (bold, its font and size)
  // A Word paragraph mark bigger than its text (docx.ts importMarkSize)
  "--mark-size",
  "--number-weight",
  "--number-style",
  "--number-caps",
  "--number-size",
  "--number-color",
  "--number-font",
  // A table cell's margins from a .docx
  "padding",
  "padding-top",
  "padding-right",
  "padding-bottom",
  "padding-left",
  "margin-left",
  // Word's right and first-line indents
  "margin-right",
  "text-indent",
  "list-style-position",
  "margin-top",
  "margin-bottom",
  // A paragraph's own tab stop (Word's forms)
  "tab-size",
  "width",
  "height",
  "vertical-align",
  // A table cell's own lines, as written or split into longhands
  ...["top", "bottom", "left", "right"].flatMap((side) => [
    `border-${side}`,
    `border-${side}-width`,
    `border-${side}-style`,
    `border-${side}-color`,
  ]),
]);

/** HTML font sizes 1–7 (execCommand / <font size>) in points. */
const FONT_SIZE_PT: Record<string, number> = {
  "1": 8,
  "2": 10,
  "3": 12,
  "4": 14,
  "5": 18,
  "6": 24,
  "7": 36,
};

export function isHtml(content: string): boolean {
  return /^\s*</.test(content);
}

function filterStyle(el: HTMLElement) {
  const style = el.getAttribute("style");
  if (style === null) return;
  const kept: string[] = [];
  for (const decl of style.split(";")) {
    const i = decl.indexOf(":");
    if (i < 0) continue;
    const prop = decl.slice(0, i).trim().toLowerCase();
    const value = decl.slice(i + 1).trim();
    if (!value || !ALLOWED_STYLES.has(prop)) continue;
    kept.push(`${prop}: ${value}`);
  }
  if (kept.length) el.setAttribute("style", kept.join("; "));
  else el.removeAttribute("style");
}

/** <font face/size/color> (from execCommand) becomes a styled <span>. */
function fontToSpan(font: HTMLElement): HTMLElement {
  const span = font.ownerDocument.createElement("span");
  const styles: string[] = [];
  const face = font.getAttribute("face");
  const size = font.getAttribute("size");
  const color = font.getAttribute("color");
  if (color) styles.push(`color: ${color}`);
  if (face) styles.push(`font-family: ${face}`);
  if (size && FONT_SIZE_PT[size])
    styles.push(`font-size: ${FONT_SIZE_PT[size]}pt`);
  const existing = font.getAttribute("style");
  if (existing) styles.push(existing);
  if (styles.length) span.setAttribute("style", styles.join("; "));
  while (font.firstChild) span.appendChild(font.firstChild);
  font.replaceWith(span);
  return span;
}

function unwrap(el: Element) {
  while (el.firstChild) el.parentNode!.insertBefore(el.firstChild, el);
  el.remove();
}

/**
 * Tidy a DOM tree in place: drop styles the editor can't show, turn <font>
 * into spans, remove whitespace between blocks (the editor shows tabs and
 * runs of spaces, so source formatting would otherwise appear as gaps),
 * and make sure there is a paragraph to type in.
 */
export function normalizeTree(root: HTMLElement) {
  const doc = root.ownerDocument;
  for (const font of Array.from(root.querySelectorAll("font")))
    fontToSpan(font as HTMLElement);

  for (const el of Array.from(root.querySelectorAll<HTMLElement>("*"))) {
    filterStyle(el);
    if (el.tagName === "SPAN" && !el.attributes.length) unwrap(el);
  }

  // Whitespace-only text between blocks, and source newlines inside text
  const walker = doc.createTreeWalker(root, 4 /* NodeFilter.SHOW_TEXT */);
  const texts: Text[] = [];
  for (let n = walker.nextNode(); n; n = walker.nextNode())
    texts.push(n as Text);
  for (const t of texts) {
    if (t.parentElement?.closest("pre")) continue;
    const parent = t.parentNode as Element | null;
    if (!parent) continue;
    const prev = t.previousSibling;
    const next = t.nextSibling;
    const betweenBlocks =
      (parent === root || BLOCK_TAGS.has(parent.nodeName)) &&
      (!prev || BLOCK_TAGS.has(prev.nodeName) || prev.nodeName === "BR") &&
      (!next || BLOCK_TAGS.has(next.nodeName));
    if (
      /^\s*$/.test(t.data) &&
      betweenBlocks &&
      !(parent.nodeName === "TD" || parent.nodeName === "TH")
    ) {
      t.remove();
      continue;
    }
    if (t.data.includes("\n")) {
      let data = t.data.replace(/\s*\n\s*/g, " ");
      const atStart =
        !prev || prev.nodeName === "BR" || BLOCK_TAGS.has(prev.nodeName);
      const atEnd =
        !next || next.nodeName === "BR" || BLOCK_TAGS.has(next.nodeName);
      if (atStart) data = data.trimStart();
      if (atEnd) data = data.trimEnd();
      if (data) t.data = data;
      else t.remove();
    }
  }

  // Inline content directly in the root goes into a paragraph
  let para: HTMLElement | null = null;
  for (const child of Array.from(root.childNodes)) {
    if (BLOCK_TAGS.has(child.nodeName)) {
      para = null;
      continue;
    }
    if (!para) {
      para = doc.createElement("p");
      root.insertBefore(para, child);
    }
    para.appendChild(child);
  }

  // Task-list items get a class so they render without bullets
  for (const ul of Array.from(root.querySelectorAll("ul"))) {
    const items = Array.from(ul.children);
    if (
      items.length &&
      items.every((li) =>
        li.querySelector(
          ":scope > input[type=checkbox], :scope > p > input[type=checkbox]",
        ),
      )
    ) {
      ul.classList.add("task-list");
      for (const box of Array.from(ul.querySelectorAll("input[type=checkbox]")))
        box.removeAttribute("disabled");
    }
  }

  if (!root.firstChild) root.appendChild(emptyParagraph(doc));
}

export function emptyParagraph(doc: Document): HTMLElement {
  const p = doc.createElement("p");
  p.appendChild(doc.createElement("br"));
  return p;
}

const ALLOWED_TAGS = new Set([
  ...BLOCK_TAGS,
  "BR",
  "B",
  "STRONG",
  "I",
  "EM",
  "U",
  "S",
  "DEL",
  "STRIKE",
  "SUB",
  "SUP",
  "SPAN",
  "A",
  "CODE",
  "MARK",
  "IMG",
  "INPUT",
  "FONT",
]);

/** Removed together with their content. */
const DROP_TAGS = new Set([
  "SCRIPT",
  "STYLE",
  "TEMPLATE",
  "NOSCRIPT",
  "FORM",
  "BUTTON",
  "SELECT",
  "TEXTAREA",
  "META",
  "LINK",
  "TITLE",
  "HEAD",
  "IFRAME",
  "OBJECT",
  "EMBED",
  "SVG",
  "MATH",
  "CANVAS",
  "VIDEO",
  "AUDIO",
]);

const KNOWN_CLASSES = new Set([
  // A tab filled with a leader, up to its tab stop
  // Page number fields in a header or footer from Word
  "hf-page",
  "hf-pages",
  // A Word frame beside the next line (the page number box)
  "hf-frame-left",
  "hf-frame-right",
  "tab-dot",
  "tab-hyphen",
  "tab-underscore",
  "doc-title",
  "doc-subtitle",
  "task-list",
  "page-break",
  // Insert > Table of contents
  "doc-toc",
  "doc-toc-title",
  "doc-toc-entry",
  "doc-toc-empty",
  "toc-1",
  "toc-2",
  "toc-3",
  // Insert > Footnote
  "fn-ref",
  "doc-footnotes",
  // Review > New comment
  "comment-anchor",
  "doc-comments",
  "doc-comment",
]);

const SAFE_URL = /^(https?:|mailto:|tel:|#|\/|\.{0,2}\/|[^:]*$)/i;
const SAFE_IMAGE = /^(https?:|data:image\/(png|jpe?g|gif|bmp|webp);|blob:)/i;

function cleanAttributes(el: Element) {
  const tag = el.tagName;
  for (const attr of Array.from(el.attributes)) {
    const name = attr.name.toLowerCase();
    const value = attr.value.trim();
    let keep = false;
    switch (name) {
      case "style":
      case "title":
        keep = true;
        break;
      case "class": {
        const classes = value.split(/\s+/).filter((c) => KNOWN_CLASSES.has(c));
        if (classes.length) el.setAttribute("class", classes.join(" "));
        else el.removeAttribute("class");
        continue;
      }
      case "href":
        keep = tag === "A" && SAFE_URL.test(value);
        break;
      case "src":
        keep = tag === "IMG" && SAFE_IMAGE.test(value);
        break;
      case "alt":
      case "width":
      case "height":
        keep =
          tag === "IMG" ||
          ((tag === "TD" || tag === "TH" || tag === "COL") && name === "width");
        break;
      case "colspan":
      case "rowspan":
        keep = tag === "TD" || tag === "TH";
        break;
      case "start":
        keep = tag === "OL";
        break;
      case "data-borders":
        // A table without lines (Word's letterheads and signature blocks)
        keep = tag === "TABLE" && value === "none";
        break;
      case "data-style":
        keep = isListStyle(tag, value);
        break;
      case "id":
        // Headings keep ids, so a table of contents can link to them
        keep = /^H[1-6]$/.test(tag) && /^[\w-]+$/.test(value);
        break;
      case "contenteditable":
        keep = (tag === "DIV" || tag === "SUP") && value === "false";
        break;
      case "data-fn":
        // Footnote marks and their notes
        keep = (tag === "SUP" || tag === "LI") && /^[\w-]+$/.test(value);
        break;
      case "data-comment":
        // Commented text and the comments themselves
        keep = (tag === "SPAN" || tag === "DIV") && /^[\w-]+$/.test(value);
        break;
      case "data-section":
        // A Word section break: the section it starts (HeaderFooter.sections)
        keep = tag === "DIV" && /^\d{1,3}$/.test(value);
        break;
      case "data-resolved":
        keep = tag === "DIV" && value === "true";
        break;
      case "data-author":
      case "data-date":
        keep = tag === "P" && value.length <= 200;
        break;
      case "type":
      case "checked":
        keep = tag === "INPUT";
        break;
      case "face":
      case "size":
      case "color":
        keep = tag === "FONT";
        break;
      case "align":
        if (
          BLOCK_TAGS.has(tag) &&
          /^(left|center|right|justify)$/i.test(value)
        ) {
          const style = el.getAttribute("style");
          el.setAttribute(
            "style",
            `${style ? style + "; " : ""}text-align: ${value.toLowerCase()}`,
          );
        }
        break;
    }
    if (!keep) el.removeAttribute(attr.name);
  }
  if (tag === "A" && el.getAttribute("href")?.startsWith("#")) {
    // A link within the document (table of contents)
    el.removeAttribute("target");
  } else if (tag === "A" && el.getAttribute("href")) {
    el.setAttribute("target", "_blank");
    el.setAttribute("rel", "noopener noreferrer");
  }
}

/** Remove anything outside the editor's subset, in place. */
function purifyTree(root: Element) {
  for (const el of Array.from(root.querySelectorAll("*"))) {
    if (!el.isConnected && !root.contains(el)) continue;
    const tag = el.tagName.toUpperCase();
    if (
      DROP_TAGS.has(tag) ||
      (tag === "INPUT" && el.getAttribute("type") !== "checkbox")
    ) {
      el.remove();
      continue;
    }
    if (tag === "IMG" && !SAFE_IMAGE.test(el.getAttribute("src") || "")) {
      el.remove();
      continue;
    }
    // Google Docs' clipboard wrapper: <b id="docs-internal-guid-…">
    if (
      !ALLOWED_TAGS.has(tag) ||
      (tag === "B" && el.id.startsWith("docs-internal-guid"))
    ) {
      // section, article, o:p, … keep their content
      unwrap(el);
      continue;
    }
    // Word's bookmark on a heading (<h1><a id="_Toc1"></a>…, from .docx):
    // the heading takes the id, so links to it keep working
    if (tag === "A" && el.id && !el.getAttribute("href")) {
      const heading = el.closest("h1, h2, h3, h4, h5, h6");
      if (heading && !heading.id && /^[\w-]+$/.test(el.id)) {
        heading.id = el.id;
      }
    }
    cleanAttributes(el);
  }
  // Comments
  const walker = root.ownerDocument.createTreeWalker(
    root,
    128 /* SHOW_COMMENT */,
  );
  const comments: Node[] = [];
  for (let n = walker.nextNode(); n; n = walker.nextNode()) comments.push(n);
  comments.forEach((c) => c.parentNode?.removeChild(c));
}

/** Clean untrusted HTML into the editor's subset. */
export function sanitizeHtml(html: string): string {
  const parsed = new DOMParser().parseFromString(
    `<!DOCTYPE html><html><body>${html}</body></html>`,
    "text/html",
  );
  const body = parsed.body;
  purifyTree(body);
  normalizeTree(body);
  return body.innerHTML;
}

/** Markdown (GitHub flavour) to editor HTML. Single newlines are line breaks. */
export function markdownToHtml(md: string): string {
  const html = marked.parse(md, { gfm: true, breaks: true, async: false });
  return sanitizeHtml(html as string);
}

let turndown: TurndownService | null = null;
function getTurndown(): TurndownService {
  if (turndown) return turndown;
  turndown = new TurndownService({
    headingStyle: "atx",
    bulletListMarker: "-",
    codeBlockStyle: "fenced",
    emDelimiter: "*",
    hr: "---",
  });
  turndown.use(gfm);
  turndown.keep(["u", "sub", "sup"]);
  turndown.addRule("pageBreak", {
    filter: (node) =>
      node.nodeName === "DIV" &&
      (node as HTMLElement).classList.contains("page-break"),
    replacement: () => "\n\n---\n\n",
  });
  turndown.addRule("strikethrough", {
    filter: ["del", "s", "strike"] as any,
    replacement: (content) => `~~${content}~~`,
  });
  return turndown;
}

/**
 * Content without its comments (Review > New comment): the list of comments
 * goes, and the commented text stays as plain text. For word counts and for
 * Markdown, HTML and text exports, which have no place for them.
 */
export function stripComments(html: string): string {
  return html
    .replace(
      /<div class="doc-comments"[^>]*>(?:<div class="doc-comment"[^>]*>[\s\S]*?<\/div>)*<\/div>/g,
      "",
    )
    .replace(
      /<span class="comment-anchor" data-comment="[\w-]+">([^<]*)<\/span>/g,
      "$1",
    );
}

export function htmlToMarkdown(html: string): string {
  return getTurndown()
    .turndown(stripComments(html))
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

/** Stored document content (HTML, or Markdown from older versions) to HTML. */
export function contentToHtml(content: string): string {
  if (!content.trim()) return "<p><br></p>";
  return isHtml(content) ? sanitizeHtml(content) : markdownToHtml(content);
}

const ENTITIES: Record<string, string> = {
  nbsp: " ",
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
};

/** Plain text of stored content, with block boundaries as line breaks. */
export function contentToText(content: string): string {
  if (!isHtml(content)) return content;
  return stripComments(content)
    .replace(/<(br|hr)\b[^>]*>/gi, "\n")
    .replace(/<\/(p|div|h[1-6]|li|blockquote|pre|tr|td|th)>/gi, "\n")
    .replace(/<[^>]*>/g, "")
    .replace(/&(#x?[0-9a-f]+|\w+);/gi, (m, e: string) => {
      if (e[0] === "#") {
        const code =
          e[1] === "x" || e[1] === "X"
            ? parseInt(e.slice(2), 16)
            : parseInt(e.slice(1), 10);
        return Number.isFinite(code) ? String.fromCodePoint(code) : m;
      }
      return ENTITIES[e.toLowerCase()] ?? m;
    });
}

export interface TextStats {
  wordCount: number;
  charCount: number;
}

export function textStats(text: string): TextStats {
  const words = text.split(/\s+/).filter((w) => /[\p{L}\p{N}]/u.test(w));
  const chars = text.replace(/\n/g, "");
  return {
    wordCount: words.length,
    charCount: chars.trim() ? chars.length : 0,
  };
}

const escapeHtml = (s: string) =>
  s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** A standalone .html file with print-friendly styling. */
export function htmlDocument(
  title: string,
  body: string,
  pageSetup?: PageSetup,
): string {
  const setup = withPageDefaults(pageSetup);
  const m = setup.margins;
  return `<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escapeHtml(title)}</title>
<style>
  body { font-family: ${setup.font ? cssFontFamily(setup.font) : "Arial, Helvetica, sans-serif"}; font-size: 11pt; max-width: ${Number(textWidth(setup).toFixed(2))}cm; margin: ${m.top}cm auto ${m.bottom}cm; padding: 0 16px; line-height: 1.5; color: #202124; white-space: pre-wrap; tab-size: 1.27cm; }
  h1, h2, h3, h4 { line-height: 1.25; }
  .doc-title { font-size: 26pt; margin: 0 0 4pt; }
  .doc-subtitle { font-size: 15pt; color: #5f6368; margin: 0 0 12pt; }
  blockquote { border-left: 3px solid #dadce0; margin: 0 0 0 0; padding-left: 16px; color: #5f6368; }
  pre { background: #f4f4f4; padding: 12px; border-radius: 4px; white-space: pre-wrap; }
  code { font-family: "Courier New", monospace; }
  table { border-collapse: collapse; width: 100%; }
  td, th { border: 1px solid #bdc1c6; padding: 4px 8px; vertical-align: top; }
  img { max-width: 100%; height: auto; }
  ul.task-list { list-style: none; padding-left: 4px; }
  ${LIST_STYLE_CSS}
  .page-break { break-after: page; }
  ${pageCss(setup)}
  @media print { body { margin: 0; max-width: none; } }
</style>
</head>
<body>
${body}
</body>
</html>`;
}
