// Word (.docx) export and import for Letter.
//
// Export walks the editor's HTML and builds a docx document with the same
// structure: styles, headings, bold/italic/underline/strike, colours,
// highlights, fonts and sizes, links, lists (nested, numbered lists restart
// per list), task lists, quotes, code blocks, tables, images, alignment,
// indentation, line spacing and page breaks.
// Import goes through mammoth to HTML and is then cleaned like a paste.

import {
  AlignmentType,
  BorderStyle,
  FrameAnchorType,
  FrameWrap,
  HorizontalPositionAlign,
  VerticalPositionAlign,
  BookmarkEnd,
  BookmarkStart,
  CommentRangeEnd,
  CommentRangeStart,
  CommentReference,
  Document,
  ExternalHyperlink,
  Footer,
  FootnoteReferenceRun,
  Header,
  HeadingLevel,
  ImageRun,
  InternalHyperlink,
  LeaderType,
  LevelFormat,
  PageBreak,
  SectionType,
  type ISectionOptions,
  PageNumber,
  PageOrientation,
  Paragraph,
  ShadingType,
  Tab,
  Table,
  TableCell,
  TableRow,
  HeightRule,
  LineRuleType,
  TabStopType,
  TextRun,
  WidthType,
  type IRunOptions,
  type ParagraphChild,
} from "docx";
import { BLOCK_TAGS, sanitizeHtml } from "./html";
import {
  type BulletStyle,
  type ListStyle,
  type NumberStyle,
  defaultNumberStyle,
  listStart,
  listStyleOf,
} from "./listStyles";
import {
  FOOTNOTES_CLASS,
  footnoteRefs,
  importMammothFootnotes,
  noteFor,
} from "./footnotes";
import {
  ANCHOR_CLASS,
  COMMENTS_CLASS,
  commentAnchors,
  importMammothComments,
  readThreads,
  readWordComments,
} from "./comments";
import {
  CELL_MARK,
  SECTION_MARK,
  LIST_MARK,
  RUN_END,
  RUN_START,
  PARAGRAPH_MARK,
  documentFont,
  readNumberLook,
  readThemeFonts,
  tableColumnWidths,
  tablePlacements,
  type TablePlacement,
  tidyDocx,
  type NumberLook,
} from "./docxPackage";
import type {
  HeaderFooter,
  PageNumberAlign,
  PageSetup,
  SectionBands,
} from "../types";
import {
  cssFontFamily,
  isDefaultPageSetup,
  LETTER_BODY_FONT,
  marginsError,
  PAPER,
  pageSetupFromTwips,
  textWidth,
  twips,
  withDocumentFont,
  withPageDefaults,
} from "./pageSetup";
import {
  type Band,
  EMPTY_HEADER_FOOTER,
  bandSlots,
  isEmptyHeaderFooter,
  lookFromHtml,
  safeLook,
  sectionHeaderFooter,
} from "./headerFooter";

type Block = Paragraph | Table;

interface RunFormat {
  bold?: boolean;
  italics?: boolean;
  /** Capitals (text-transform: uppercase) and small capitals */
  allCaps?: boolean;
  smallCaps?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  highlight?: string;
  size?: number; // half-points
  font?: string;
  superScript?: boolean;
  subScript?: boolean;
  link?: string;
}

interface ParagraphProps {
  heading?: (typeof HeadingLevel)[keyof typeof HeadingLevel];
  alignment?: (typeof AlignmentType)[keyof typeof AlignmentType];
  indentLeft?: number; // twips
  indentRight?: number; // twips
  /** First line: positive indents it, negative hangs it (twips) */
  indentFirst?: number;
  lineSpacing?: number; // 240 = single
  lineRule?: "auto" | "exact" | "atleast";
  spaceBefore?: number; // twips
  spaceAfter?: number; // twips
  /** The paragraph's own left tab stop and its leader */
  /** A line under the paragraph: points and RRGGBB */
  rule?: { size: number; color: string };
  tabStop?: {
    position: number; // twips
    leader?: (typeof LeaderType)[keyof typeof LeaderType];
  };
  bullet?: number;
  numbering?: { level: number; instance: number; reference?: string };
  quote?: boolean;
  code?: boolean;
  runFormat?: RunFormat;
  /** A Word frame to that side, the next line beside it (hf-frame-*) */
  frame?: "left" | "right";
}

/** Word's tab leaders for Letter's leader classes (tab-dot …) */
const TAB_LEADERS: Record<
  string,
  (typeof LeaderType)[keyof typeof LeaderType]
> = {
  dot: LeaderType.DOT,
  hyphen: LeaderType.HYPHEN,
  underscore: LeaderType.UNDERSCORE,
};

/** Usable width of an A4 page with 2.5 cm margins, in CSS pixels. */
const MAX_IMAGE_WIDTH = 605;

const NAMED_COLORS: Record<string, string> = {
  black: "000000",
  white: "FFFFFF",
  red: "FF0000",
  green: "008000",
  blue: "0000FF",
  yellow: "FFFF00",
  orange: "FFA500",
  purple: "800080",
  gray: "808080",
  grey: "808080",
};

/** CSS colour to RRGGBB, or undefined for transparent / unknown. */
export function cssColorToHex(
  value: string | null | undefined,
): string | undefined {
  if (!value) return undefined;
  const v = value.trim().toLowerCase();
  if (v === "transparent" || v === "inherit" || v === "initial")
    return undefined;
  let m = /^#([0-9a-f]{3})$/.exec(v);
  if (m)
    return m[1]!
      .split("")
      .map((c) => c + c)
      .join("")
      .toUpperCase();
  m = /^#([0-9a-f]{6})$/.exec(v);
  if (m) return m[1]!.toUpperCase();
  m = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)(?:[\s,/]+([\d.]+%?))?\s*\)$/.exec(
    v,
  );
  if (m) {
    if (m[4] !== undefined && parseFloat(m[4]) === 0) return undefined;
    return [m[1], m[2], m[3]]
      .map((n) => Math.min(255, Number(n)).toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase();
  }
  return NAMED_COLORS[v];
}

const KEYWORD_SIZES: Record<string, number> = {
  "xx-small": 7,
  "x-small": 7.5,
  small: 10,
  medium: 12,
  large: 13.5,
  "x-large": 18,
  "xx-large": 24,
  "xxx-large": 36,
};

/** CSS font-size to points (relative sizes are ignored). */
export function cssSizeToPt(
  value: string | null | undefined,
): number | undefined {
  if (!value) return undefined;
  const v = value.trim().toLowerCase();
  if (KEYWORD_SIZES[v]) return KEYWORD_SIZES[v];
  const m = /^([\d.]+)(pt|px)$/.exec(v);
  if (!m) return undefined;
  const n = parseFloat(m[1]!);
  return m[2] === "pt" ? n : Math.round(n * 0.75 * 2) / 2;
}

function firstFont(value: string): string | undefined {
  const f = value
    .split(",")[0]
    ?.trim()
    .replace(/^["']|["']$/g, "");
  if (
    !f ||
    /^(-apple-system|blinkmacsystemfont|system-ui|sans-serif|serif|monospace)$/i.test(
      f,
    )
  )
    return undefined;
  return f;
}

/** Word bookmark names: letters, digits and _, starting with a letter. */
export function bookmarkName(id: string): string {
  return ("_h_" + id.replace(/[^\w]/g, "_")).slice(0, 40);
}

function styleOf(el: Element, prop: string): string | undefined {
  return (el as HTMLElement).style?.getPropertyValue(prop) || undefined;
}

function inlineFormat(el: Element, base: RunFormat): RunFormat {
  const f: RunFormat = { ...base };
  switch (el.tagName) {
    case "B":
    case "STRONG":
      f.bold = true;
      break;
    case "I":
    case "EM":
      f.italics = true;
      break;
    case "U":
      f.underline = true;
      break;
    case "S":
    case "DEL":
    case "STRIKE":
      f.strike = true;
      break;
    case "SUP":
      f.superScript = true;
      break;
    case "SUB":
      f.subScript = true;
      break;
    case "CODE":
      f.font = "Courier New";
      break;
    case "MARK":
      f.highlight = "FFFF00";
      break;
    case "A":
      f.link = el.getAttribute("href") || undefined;
      break;
  }
  const weight = styleOf(el, "font-weight");
  if (weight)
    f.bold = weight === "bold" || weight === "bolder" || Number(weight) >= 600;
  const fontStyle = styleOf(el, "font-style");
  if (fontStyle) f.italics = fontStyle === "italic" || fontStyle === "oblique";
  const transform = styleOf(el, "text-transform");
  if (transform) f.allCaps = transform === "uppercase";
  const variant =
    styleOf(el, "font-variant-caps") || styleOf(el, "font-variant");
  if (variant) f.smallCaps = variant.includes("small-caps");
  const deco =
    styleOf(el, "text-decoration-line") || styleOf(el, "text-decoration");
  if (deco) {
    if (deco.includes("underline")) f.underline = true;
    if (deco.includes("line-through")) f.strike = true;
  }
  const color = cssColorToHex(styleOf(el, "color"));
  if (color) f.color = color;
  const bg = cssColorToHex(styleOf(el, "background-color"));
  if (bg) f.highlight = bg;
  const size = cssSizeToPt(styleOf(el, "font-size"));
  if (size) f.size = Math.round(size * 2);
  const family = styleOf(el, "font-family");
  if (family) f.font = firstFont(family) ?? f.font;
  return f;
}

function runOptions(f: RunFormat): IRunOptions {
  return {
    bold: f.bold,
    italics: f.italics,
    allCaps: f.allCaps,
    smallCaps: f.smallCaps,
    underline: f.underline ? {} : undefined,
    strike: f.strike,
    color: f.color ?? (f.link ? "1155CC" : undefined),
    shading: f.highlight
      ? { type: ShadingType.CLEAR, fill: f.highlight, color: "auto" }
      : undefined,
    size: f.size,
    font: f.font,
    superScript: f.superScript,
    subScript: f.subScript,
  };
}

function textRun(text: string, f: RunFormat): TextRun {
  const external = f.link && !f.link.startsWith("#");
  const opts = runOptions(external ? { ...f, underline: true } : f);
  if (!text.includes("\t")) return new TextRun({ ...opts, text });
  const children: (string | Tab)[] = [];
  text.split("\t").forEach((part, i) => {
    if (i) children.push(new Tab());
    if (part) children.push(part);
  });
  return new TextRun({ ...opts, children });
}

// ---------- images ----------

type ImageType = "png" | "jpg" | "gif" | "bmp";

export function imageSize(
  bytes: Uint8Array,
): { width: number; height: number } | null {
  const u16 = (i: number) => (bytes[i]! << 8) | bytes[i + 1]!;
  const u32 = (i: number) =>
    ((bytes[i]! << 24) |
      (bytes[i + 1]! << 16) |
      (bytes[i + 2]! << 8) |
      bytes[i + 3]!) >>>
    0;
  // PNG
  if (bytes[0] === 0x89 && bytes[1] === 0x50)
    return { width: u32(16), height: u32(20) };
  // GIF
  if (bytes[0] === 0x47 && bytes[1] === 0x49)
    return {
      width: bytes[6]! | (bytes[7]! << 8),
      height: bytes[8]! | (bytes[9]! << 8),
    };
  // BMP
  if (bytes[0] === 0x42 && bytes[1] === 0x4d) {
    const le = (i: number) =>
      bytes[i]! |
      (bytes[i + 1]! << 8) |
      (bytes[i + 2]! << 16) |
      (bytes[i + 3]! << 24);
    return { width: le(18), height: Math.abs(le(22)) };
  }
  // JPEG: find a start-of-frame marker
  if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    let i = 2;
    while (i + 9 < bytes.length) {
      if (bytes[i] !== 0xff) return null;
      const marker = bytes[i + 1]!;
      const len = u16(i + 2);
      if (
        marker >= 0xc0 &&
        marker <= 0xcf &&
        ![0xc4, 0xc8, 0xcc].includes(marker)
      )
        return { width: u16(i + 7), height: u16(i + 5) };
      i += 2 + len;
    }
  }
  return null;
}

function imageType(mime: string, bytes: Uint8Array): ImageType | null {
  if (/png/.test(mime) || bytes[0] === 0x89) return "png";
  if (/jpe?g/.test(mime) || (bytes[0] === 0xff && bytes[1] === 0xd8))
    return "jpg";
  if (/gif/.test(mime) || bytes[0] === 0x47) return "gif";
  if (/bmp/.test(mime) || (bytes[0] === 0x42 && bytes[1] === 0x4d))
    return "bmp";
  return null;
}

function base64ToBytes(b64: string): Uint8Array {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

async function loadImage(
  src: string,
): Promise<{ bytes: Uint8Array; mime: string } | null> {
  const m = /^data:([^;,]+)(;base64)?,(.*)$/s.exec(src);
  if (m) {
    const bytes = m[2]
      ? base64ToBytes(m[3]!)
      : new TextEncoder().encode(decodeURIComponent(m[3]!));
    return { bytes, mime: m[1]! };
  }
  try {
    const res = await fetch(src);
    if (!res.ok) return null;
    return {
      bytes: new Uint8Array(await res.arrayBuffer()),
      mime: res.headers.get("content-type") || "",
    };
  } catch {
    return null; // cross-origin images without CORS can't be embedded
  }
}

// ---------- walking the HTML ----------

type NumberingLevel = {
  level: number;
  format: (typeof LevelFormat)[keyof typeof LevelFormat];
  text: string;
  start?: number;
  alignment: (typeof AlignmentType)[keyof typeof AlignmentType];
  style: {
    paragraph: {
      indent: { left: number; hanging?: number; firstLine?: number };
    };
    run?: NumberRun;
  };
};

/** A Word level's number formatting (its w:rPr), as docx writes it. */
type NumberRun = {
  bold?: boolean;
  italics?: boolean;
  smallCaps?: boolean;
  allCaps?: boolean;
  size?: number;
  color?: string;
  font?: string;
};

/** A list number's look as a Word level's run properties. */
export function numberRun(look: NumberLook): NumberRun {
  const run: NumberRun = {};
  if (look.bold !== undefined) run.bold = look.bold;
  if (look.italic !== undefined) run.italics = look.italic;
  if (look.caps === "small") run.smallCaps = true;
  else if (look.caps === "all") run.allCaps = true;
  else if (look.caps === "none") run.smallCaps = false;
  if (look.size) run.size = look.size;
  if (look.color) run.color = look.color;
  if (look.font) run.font = look.font;
  return run;
}

// Each style's Word number format and the text around the number
const NUMBER_FORMATS: Record<
  NumberStyle,
  [NumberingLevel["format"], string, string]
> = {
  decimal: [LevelFormat.DECIMAL, "", "."],
  "decimal-paren": [LevelFormat.DECIMAL, "", ")"],
  "lower-alpha": [LevelFormat.LOWER_LETTER, "", "."],
  "upper-alpha": [LevelFormat.UPPER_LETTER, "", "."],
  "lower-roman": [LevelFormat.LOWER_ROMAN, "", "."],
  "upper-roman": [LevelFormat.UPPER_ROMAN, "", "."],
  outline: [LevelFormat.DECIMAL, "", ""],
  "lower-alpha-parens": [LevelFormat.LOWER_LETTER, "(", ")"],
  "lower-roman-parens": [LevelFormat.LOWER_ROMAN, "(", ")"],
};

const BULLET_GLYPHS: Record<BulletStyle, string> = {
  disc: "•",
  circle: "○",
  square: "■",
  dash: "–",
  arrow: "➢",
  check: "✓",
};

/**
 * Word numbering levels for a list at `level` with a marker style and a
 * start: that level as styled, the others as Letter's defaults. An
 * outline list's numbers start with `prefix`, the numbers of the clauses
 * it sits in ("1." for 1.1, 1.2 …).
 */
export function numberingLevels(
  ordered: boolean,
  level: number,
  style: ListStyle | null,
  start: number,
  prefix = "",
  wordIndent?: { left: number; first: number },
  look?: NumberLook,
): NumberingLevel[] {
  const run = look ? numberRun(look) : undefined;
  return Array.from({ length: 9 }, (_, l) => {
    const indent: NumberingLevel["style"]["paragraph"]["indent"] =
      l === level && wordIndent
        ? {
            left: wordIndent.left,
            ...(wordIndent.first < 0
              ? { hanging: -wordIndent.first }
              : { firstLine: wordIndent.first }),
          }
        : { left: 720 * (l + 1), hanging: 360 };
    if (!ordered) {
      const own = l === level && style ? (style as BulletStyle) : null;
      const glyph = own
        ? BULLET_GLYPHS[own]
        : (["•", "○", "■"] as const)[l % 3]!;
      return {
        level: l,
        format: LevelFormat.BULLET,
        text: glyph,
        alignment: AlignmentType.START,
        style: {
          paragraph: { indent },
          ...(l === level && run ? { run } : {}),
        },
      };
    }
    const numberStyle =
      l === level && style ? (style as NumberStyle) : defaultNumberStyle(l);
    const [format, before, after] = NUMBER_FORMATS[numberStyle];
    const outer = l === level && numberStyle === "outline" ? prefix : "";
    return {
      level: l,
      format,
      text: `${outer}${before}%${l + 1}${after}`,
      ...(l === level && start > 1 ? { start } : {}),
      alignment: AlignmentType.START,
      style: { paragraph: { indent }, ...(l === level && run ? { run } : {}) },
    };
  });
}

/**
 * The numbers of the numbered items a list sits in, written before its own
 * outline numbers: "1." for the 1.1, 1.2 … under clause 1.
 */
function outlinePrefix(list: Element): string {
  const numbers: number[] = [];
  for (let li = list.parentElement; li; li = li.parentElement) {
    if (li.tagName !== "LI") continue;
    const parent = li.parentElement;
    if (parent?.tagName !== "OL") break;
    const items = Array.from(parent.children).filter((c) => c.tagName === "LI");
    numbers.unshift(listStart(parent) + items.indexOf(li));
  }
  return numbers.map((n) => `${n}.`).join("");
}

/**
 * A table's grid in twips from the percent widths on its columns
 * (<colgroup>), or on its first row's cells (Word's column widths, as
 * imported), or undefined.
 */
function columnWidthsOf(
  tr: Element | undefined,
  table?: Element,
  total = MAX_IMAGE_WIDTH * 15,
): number[] | undefined {
  const cols = table
    ? Array.from(table.children)
        .filter((c) => c.tagName === "COLGROUP")
        .flatMap((g) => Array.from(g.children))
    : [];
  const fromCols = cols.map((col) => {
    const width = styleOf(col, "width");
    return width?.endsWith("%") ? parseFloat(width) : NaN;
  });
  const spanned = tr
    ? Array.from(tr.children)
        .filter((c) => c.tagName === "TD" || c.tagName === "TH")
        .reduce((n, c) => n + (Number(c.getAttribute("colspan")) || 1), 0)
    : 0;
  if (fromCols.length === spanned && fromCols.every((pct) => pct > 0))
    return fromCols.map((pct) => Math.round((total * pct) / 100));
  if (!tr) return undefined;
  const widths: number[] = [];
  for (const cell of Array.from(tr.children)) {
    if (cell.tagName !== "TD" && cell.tagName !== "TH") continue;
    const width = styleOf(cell, "width");
    const pct = width?.endsWith("%") ? parseFloat(width) : NaN;
    if (!(pct > 0)) return undefined;
    const span = Number(cell.getAttribute("colspan")) || 1;
    for (let i = 0; i < span; i++)
      widths.push(Math.round((total * pct) / 100 / span));
  }
  return widths.length ? widths : undefined;
}

class Builder {
  blocks: Block[] = [];
  /** Where each Word section after the first starts in `blocks`, by section */
  sectionStarts: { index: number; at: number }[] = [];
  /** Word footnotes by number, and the number of each footnote mark */
  footnotes: Record<number, { children: Paragraph[] }> = {};
  private footnoteNumbers = new Map<string, number>();
  /** Word comments, and where each one's text starts and ends */
  comments: {
    id: number;
    author: string;
    initials: string;
    date?: Date;
    children: Paragraph[];
  }[] = [];
  private commentNumbers = new Map<string, number>();
  private commentStarts = new Set<HTMLElement>();
  private commentEnds = new Set<HTMLElement>();
  private listInstance = 0;
  /** Numbering definitions for styled lists and lists that start later */
  numberingConfigs = new Map<string, NumberingLevel[]>();
  private images = new Map<string, Awaited<ReturnType<typeof loadImage>>>();

  constructor(private root: HTMLElement) {}

  async preloadImages() {
    const srcs = new Set(
      Array.from(this.root.querySelectorAll("img"))
        .map((img) => img.getAttribute("src"))
        .filter((s): s is string => !!s),
    );
    await Promise.all(
      Array.from(srcs).map(async (src) =>
        this.images.set(src, await loadImage(src)),
      ),
    );
  }

  private imageRun(img: HTMLImageElement): ParagraphChild | null {
    const src = img.getAttribute("src");
    const loaded = src ? this.images.get(src) : null;
    if (!loaded) return null;
    const type = imageType(loaded.mime, loaded.bytes);
    if (!type) return null;
    const natural = imageSize(loaded.bytes) ?? { width: 300, height: 200 };
    const attrW = parseFloat(
      img.getAttribute("width") || styleOf(img, "width") || "",
    );
    const attrH = parseFloat(img.getAttribute("height") || "");
    let width = attrW > 0 ? attrW : natural.width;
    let height =
      attrH > 0 ? attrH : (width * natural.height) / Math.max(1, natural.width);
    const pct = /([\d.]+)%/.exec(styleOf(img, "width") || "");
    if (pct) {
      width = (MAX_IMAGE_WIDTH * parseFloat(pct[1]!)) / 100;
      height = (width * natural.height) / Math.max(1, natural.width);
    }
    if (width > MAX_IMAGE_WIDTH) {
      height = (height * MAX_IMAGE_WIDTH) / width;
      width = MAX_IMAGE_WIDTH;
    }
    return new ImageRun({
      type,
      data: loaded.bytes,
      transformation: { width: Math.round(width), height: Math.round(height) },
      altText: img.alt
        ? { name: img.alt, description: img.alt, title: img.alt }
        : undefined,
    } as any);
  }

  /** Runs for the inline content of a node. */
  /** Number the footnote marks and build their notes (before walking). */
  footnotesFrom(root: HTMLElement) {
    const refs = footnoteRefs(root);
    refs.forEach((sup, i) => {
      const id = sup.dataset.fn;
      if (id && !this.footnoteNumbers.has(id)) {
        this.footnoteNumbers.set(id, i + 1);
      }
    });
    for (const [id, n] of this.footnoteNumbers) {
      const note = noteFor(root, id);
      const body = this.blocks;
      this.blocks = [];
      if (note) this.walk(note, {});
      const paragraphs = this.blocks.filter(
        (b): b is Paragraph => b instanceof Paragraph,
      );
      this.blocks = body;
      this.footnotes[n] = {
        children: paragraphs.length ? paragraphs : [new Paragraph("")],
      };
    }
  }

  /** Comments become Word comments on the same text (replies follow in them). */
  commentsFrom(root: HTMLElement) {
    for (const thread of readThreads(root)) {
      const [first, ...replies] = thread.entries;
      if (!first) continue;
      const anchors = commentAnchors(root, thread.id);
      const n = this.comments.length;
      this.commentNumbers.set(thread.id, n);
      this.commentStarts.add(anchors[0]!);
      this.commentEnds.add(anchors[anchors.length - 1]!);
      const date = new Date(first.date);
      this.comments.push({
        id: n,
        author: first.author,
        initials: first.author
          .split(/\s+/)
          .filter(Boolean)
          .map((w) => w[0]!.toUpperCase())
          .join("")
          .slice(0, 3),
        date: isNaN(date.getTime()) ? undefined : date,
        children: [
          new Paragraph(first.text),
          ...replies.map(
            (r) =>
              new Paragraph({
                children: [
                  new TextRun({ text: `${r.author}: `, bold: true }),
                  new TextRun(r.text),
                ],
              }),
          ),
        ],
      });
    }
  }

  private inline(node: Node, f: RunFormat, out: ParagraphChild[]) {
    if (node.nodeType === 3) {
      const text = (node as Text).data;
      if (text) out.push(textRun(text, f));
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as HTMLElement;
    if (el.tagName === "BR") {
      // A paragraph's last line break only keeps an empty one open
      if (!isTrailingBreak(el)) out.push(new TextRun({ break: 1 }));
      return;
    }
    if (el.tagName === "SUP" && el.classList.contains("fn-ref")) {
      const n = this.footnoteNumbers.get(el.dataset.fn ?? "");
      if (n) out.push(new FootnoteReferenceRun(n));
      return;
    }
    if (el.tagName === "IMG") {
      const run = this.imageRun(el as HTMLImageElement);
      if (run) out.push(run);
      else if ((el as HTMLImageElement).alt)
        out.push(textRun(`[${(el as HTMLImageElement).alt}]`, f));
      return;
    }
    if (el.tagName === "INPUT") {
      if ((el as HTMLInputElement).type === "checkbox")
        out.push(textRun(el.hasAttribute("checked") ? "☑ " : "☐ ", f));
      return;
    }
    if (
      el.tagName === "SPAN" &&
      (el.classList.contains("hf-page") || el.classList.contains("hf-pages"))
    ) {
      // A header's page number field
      out.push(
        new TextRun({
          ...runOptions(inlineFormat(el, f)),
          children: [
            el.classList.contains("hf-page")
              ? PageNumber.CURRENT
              : PageNumber.TOTAL_PAGES,
          ],
        }),
      );
      return;
    }
    if (el.tagName === "SPAN" && el.classList.contains(ANCHOR_CLASS)) {
      const n = this.commentNumbers.get(el.dataset.comment ?? "");
      if (n === undefined) {
        el.childNodes.forEach((c) => this.inline(c, f, out));
        return;
      }
      if (this.commentStarts.has(el)) out.push(new CommentRangeStart(n) as any);
      el.childNodes.forEach((c) => this.inline(c, inlineFormat(el, f), out));
      if (this.commentEnds.has(el)) {
        out.push(new CommentRangeEnd(n) as any);
        out.push(new TextRun({ children: [new CommentReference(n)] }));
      }
      return;
    }
    const nf = inlineFormat(el, f);
    if (el.tagName === "A" && nf.link) {
      const children: ParagraphChild[] = [];
      el.childNodes.forEach((c) => this.inline(c, nf, children));
      // "#heading" links to a bookmark (table of contents entries)
      out.push(
        nf.link.startsWith("#")
          ? new InternalHyperlink({
              anchor: bookmarkName(nf.link.slice(1)),
              children: children as any,
            })
          : new ExternalHyperlink({ link: nf.link, children: children as any }),
      );
      return;
    }
    el.childNodes.forEach((c) => this.inline(c, nf, out));
  }

  private paragraphProps(
    el: Element | null,
    base: ParagraphProps,
  ): ParagraphProps {
    const p: ParagraphProps = { ...base };
    if (!el) return p;
    const align = (
      styleOf(el, "text-align") ||
      el.getAttribute("align") ||
      ""
    ).toLowerCase();
    const frame = /\bhf-frame-(left|right)\b/.exec(el.className)?.[1];
    if (frame) p.frame = frame as "left" | "right";
    else delete p.frame;
    if (align === "center") p.alignment = AlignmentType.CENTER;
    else if (align === "right") p.alignment = AlignmentType.RIGHT;
    else if (align === "justify") p.alignment = AlignmentType.JUSTIFIED;
    else if (align === "left") p.alignment = AlignmentType.LEFT;
    const margin = styleOf(el, "margin-left");
    if (margin) {
      const px = parseFloat(margin) * (margin.endsWith("pt") ? 4 / 3 : 1);
      if (px > 0) p.indentLeft = (p.indentLeft ?? 0) + Math.round(px * 15);
    }
    const marginRight = styleOf(el, "margin-right");
    if (marginRight) {
      const twips = cssTwips(marginRight);
      if (twips > 0) p.indentRight = twips;
    }
    const textIndent = styleOf(el, "text-indent");
    if (textIndent) {
      const twips = cssTwips(textIndent);
      if (twips) p.indentFirst = twips;
    }
    const lh = styleOf(el, "line-height");
    // Word's own spacing, kept from the import while the line height is
    // the one the import set
    const word = /^(\d+) (auto|exact|atleast)$/.exec(
      styleOf(el, "--word-line")?.trim() ?? "",
    );
    if (word) {
      p.lineSpacing = Number(word[1]);
      p.lineRule = word[2] as ParagraphProps["lineRule"];
    } else if (lh && /^[\d.]+$/.test(lh))
      p.lineSpacing = Math.round(parseFloat(lh) * 240);
    const twips = (value: string) =>
      Math.round(parseFloat(value) * (value.endsWith("px") ? 15 : 20));
    const top = styleOf(el, "margin-top");
    if (top && /^[\d.]+(pt|px)$/.test(top)) p.spaceBefore = twips(top);
    const bottom = styleOf(el, "margin-bottom");
    if (bottom && /^[\d.]+(pt|px)$/.test(bottom)) p.spaceAfter = twips(bottom);
    // A line under the paragraph, as one declaration or its longhands
    const rule = styleOf(el, "border-bottom") ?? "";
    const ruleWidth =
      styleOf(el, "border-bottom-width") ?? /([\d.]+(?:pt|px))/.exec(rule)?.[1];
    const ruleStyle =
      styleOf(el, "border-bottom-style") ??
      /\b(solid|dashed|dotted|double)\b/.exec(rule)?.[1];
    const ruleColor =
      styleOf(el, "border-bottom-color") ??
      /(#[0-9a-f]{3,6}|rgb\([^)]*\))/i.exec(rule)?.[1];
    if (ruleWidth && ruleStyle && ruleStyle !== "none") {
      const pt = parseFloat(ruleWidth) * (ruleWidth.endsWith("px") ? 0.75 : 1);
      if (pt > 0)
        p.rule = { size: pt, color: cssColorToHex(ruleColor) ?? "000000" };
    }
    const tab = styleOf(el, "tab-size");
    if (tab && /^[\d.]+(pt|px|cm)$/.test(tab)) {
      const position = tab.endsWith("cm")
        ? Math.round(parseFloat(tab) * 567)
        : twips(tab);
      const filled = el.querySelector(".tab-dot, .tab-hyphen, .tab-underscore");
      const leader = filled
        ? TAB_LEADERS[filled.className.replace(/^.*tab-(\w+).*$/, "$1")]
        : undefined;
      if (position > 0) p.tabStop = { position, ...(leader ? { leader } : {}) };
    }
    return p;
  }

  private makeParagraph(
    children: ParagraphChild[],
    p: ParagraphProps,
  ): Paragraph {
    return new Paragraph({
      children,
      heading: p.heading,
      alignment: p.alignment,
      indent:
        p.indentLeft || p.indentRight || p.indentFirst
          ? {
              left: p.indentLeft || undefined,
              right: p.indentRight || undefined,
              ...(p.indentFirst! > 0 ? { firstLine: p.indentFirst } : {}),
              ...(p.indentFirst! < 0 ? { hanging: -p.indentFirst! } : {}),
            }
          : undefined,
      tabStops: p.tabStop
        ? [{ type: TabStopType.LEFT, ...p.tabStop }]
        : undefined,
      spacing:
        p.lineSpacing ||
        p.spaceBefore !== undefined ||
        p.spaceAfter !== undefined
          ? {
              ...(p.lineSpacing ? { line: p.lineSpacing } : {}),
              ...(p.lineRule && p.lineRule !== "auto"
                ? {
                    lineRule:
                      p.lineRule === "exact"
                        ? LineRuleType.EXACT
                        : LineRuleType.AT_LEAST,
                  }
                : {}),
              ...(p.spaceBefore !== undefined ? { before: p.spaceBefore } : {}),
              ...(p.spaceAfter !== undefined ? { after: p.spaceAfter } : {}),
            }
          : undefined,
      // Sized by its text, as Word's page number boxes are (no w:w, w:h)
      frame: p.frame
        ? {
            type: "alignment",
            alignment: {
              x:
                p.frame === "right"
                  ? HorizontalPositionAlign.RIGHT
                  : HorizontalPositionAlign.LEFT,
              y: VerticalPositionAlign.TOP,
            },
            anchor: {
              horizontal: FrameAnchorType.MARGIN,
              vertical: FrameAnchorType.TEXT,
            },
            wrap: FrameWrap.AROUND,
            width: undefined as unknown as number,
            height: undefined as unknown as number,
          }
        : undefined,
      bullet: p.bullet !== undefined ? { level: p.bullet } : undefined,
      numbering: p.numbering
        ? {
            reference: p.numbering.reference ?? "letter-ordered",
            level: p.numbering.level,
            instance: p.numbering.instance,
          }
        : undefined,
      border: p.rule
        ? {
            bottom: {
              style: BorderStyle.SINGLE,
              size: Math.max(2, Math.round(p.rule.size * 8)),
              color: p.rule.color,
              space: 4,
            },
          }
        : p.quote
          ? {
              left: {
                style: BorderStyle.SINGLE,
                size: 12,
                color: "DADCE0",
                space: 8,
              },
            }
          : undefined,
      shading: p.code
        ? { type: ShadingType.CLEAR, fill: "F4F4F4", color: "auto" }
        : undefined,
    });
  }

  /**
   * One paragraph from an element's inline content. A heading with an id is
   * bookmarked, so table of contents links reach it in Word.
   */
  private paragraphFrom(el: Element, p: ParagraphProps) {
    const children: ParagraphChild[] = [];
    const f = {
      ...(p.runFormat ?? {}),
      ...inlineFormat(el, p.runFormat ?? {}),
    };
    el.childNodes.forEach((c) => this.inline(c, f, children));
    const id = /^H[1-6]$/.test(el.tagName) ? el.getAttribute("id") : null;
    this.blocks.push(
      this.makeParagraph(
        id ? this.bookmarked(bookmarkName(id), children) : children,
        p,
      ),
    );
  }

  private bookmarkCount = 0;

  /**
   * Content wrapped in a bookmark. (docx's own Bookmark gives every
   * bookmark the same number, which Word may reject, so number them here.)
   */
  private bookmarked(
    name: string,
    children: ParagraphChild[],
  ): ParagraphChild[] {
    const n = ++this.bookmarkCount;
    return [
      new BookmarkStart(name, n) as unknown as ParagraphChild,
      ...children,
      new BookmarkEnd(n) as unknown as ParagraphChild,
    ];
  }

  /** A table of contents: its title, then entries indented by level. */
  private toc(el: HTMLElement) {
    for (const p of Array.from(el.children)) {
      if (p.classList.contains("doc-toc-empty")) continue;
      if (p.classList.contains("doc-toc-title")) {
        this.paragraphFrom(p, { runFormat: { bold: true, size: 28 } });
        continue;
      }
      const level = Number(/toc-(\d)/.exec(p.className)?.[1] ?? 1);
      // Entries read like Word's: plain text, not blue links
      this.paragraphFrom(p, {
        indentLeft: (level - 1) * 360,
        runFormat: { color: "202124" },
      });
    }
  }

  /** Walk block-level children of a container. */
  walk(container: Element, base: ParagraphProps) {
    let pending: Node[] = [];
    const flush = () => {
      if (!pending.length) return;
      const children: ParagraphChild[] = [];
      for (const n of pending) this.inline(n, base.runFormat ?? {}, children);
      pending = [];
      if (children.length) this.blocks.push(this.makeParagraph(children, base));
    };
    container.childNodes.forEach((node) => {
      if (node.nodeType === 1 && BLOCK_TAGS.has(node.nodeName)) {
        flush();
        this.block(node as HTMLElement, base);
      } else if (
        node.nodeType === 1 ||
        (node.nodeType === 3 && (node as Text).data.trim())
      ) {
        pending.push(node);
      }
    });
    flush();
  }

  private block(el: HTMLElement, base: ParagraphProps) {
    const p = this.paragraphProps(el, base);
    switch (el.tagName) {
      case "H1":
      case "H2":
      case "H3":
      case "H4":
      case "H5":
      case "H6": {
        const levels = [
          HeadingLevel.HEADING_1,
          HeadingLevel.HEADING_2,
          HeadingLevel.HEADING_3,
          HeadingLevel.HEADING_4,
          HeadingLevel.HEADING_5,
          HeadingLevel.HEADING_6,
        ];
        this.paragraphFrom(el, {
          ...p,
          heading: levels[Number(el.tagName[1]) - 1],
        });
        return;
      }
      case "P":
        if (el.classList.contains("doc-title")) {
          this.paragraphFrom(el, { ...p, heading: HeadingLevel.TITLE });
          return;
        }
        if (el.classList.contains("doc-subtitle")) {
          this.paragraphFrom(el, {
            ...p,
            runFormat: { ...p.runFormat, size: 30, color: "5F6368" },
          });
          return;
        }
        if (this.hasBlockChildren(el)) this.walk(el, p);
        else this.paragraphFrom(el, p);
        return;
      case "DIV":
        // Footnotes go to Word's own footnotes (see footnotesFrom)
        if (el.classList.contains(FOOTNOTES_CLASS)) return;
        // Comments go to Word's own comments (see commentsFrom)
        if (el.classList.contains(COMMENTS_CLASS)) return;
        if (el.classList.contains("doc-toc")) {
          this.toc(el);
          return;
        }
        if (el.classList.contains("page-break")) {
          // A Word section break starts a section of its own (its header
          // and footer); a page break is a break in the text
          const section = Number(el.getAttribute("data-section"));
          if (section > 0 && el.parentElement?.tagName === "BODY")
            this.sectionStarts.push({ index: section, at: this.blocks.length });
          else this.blocks.push(new Paragraph({ children: [new PageBreak()] }));
          return;
        }
        if (this.hasBlockChildren(el)) this.walk(el, p);
        else this.paragraphFrom(el, p);
        return;
      case "BLOCKQUOTE":
        this.walk(el, {
          ...p,
          quote: true,
          indentLeft: (p.indentLeft ?? 0) + 360,
          runFormat: { ...p.runFormat, color: "5F6368" },
        });
        return;
      case "PRE":
        // Each source line is its own line in one shaded paragraph
        this.blocks.push(
          this.makeParagraph(
            (el.textContent || "")
              .replace(/\n$/, "")
              .split("\n")
              .map(
                (line, i) =>
                  new TextRun({
                    text: line,
                    font: "Courier New",
                    size: 20,
                    break: i ? 1 : 0,
                  }),
              ),
            { ...p, code: true },
          ),
        );
        return;
      case "HR":
        this.blocks.push(
          new Paragraph({
            children: [],
            border: {
              bottom: {
                style: BorderStyle.SINGLE,
                size: 6,
                color: "BDC1C6",
                space: 1,
              },
            },
          }),
        );
        return;
      case "UL":
      case "OL":
        this.list(el, p, 0);
        return;
      case "TABLE":
        this.table(el);
        return;
      case "LI":
        this.list(el.parentElement ?? el, p, 0);
        return;
      default:
        this.walk(el, p);
    }
  }

  private hasBlockChildren(el: Element) {
    return Array.from(el.children).some((c) => BLOCK_TAGS.has(c.tagName));
  }

  /**
   * A numbering definition for a list with its own marker style or start
   * (Format > Bullets and numbering), or undefined for the defaults.
   */
  private listReference(listEl: Element, level: number): string | undefined {
    const style = listStyleOf(listEl);
    const start = listEl.tagName === "OL" ? listStart(listEl) : 1;
    const indent = listWordIndent(listEl);
    const look = listNumberLook(listEl);
    if (!style && start === 1 && !indent && !look) return undefined;
    const prefix = style === "outline" ? outlinePrefix(listEl) : "";
    const key = `letter-list-${listEl.tagName}-${style ?? "default"}-${level}-${start}-${prefix}-${indent ? `${indent.left}:${indent.first}` : ""}-${
      look
        ? Object.entries(look)
            .map(([k, v]) => `${k}${v}`)
            .join(":")
            .replace(/[^\w:]/g, "")
        : ""
    }`;
    if (!this.numberingConfigs.has(key))
      this.numberingConfigs.set(
        key,
        numberingLevels(
          listEl.tagName === "OL",
          level,
          style,
          start,
          prefix,
          indent,
          look,
        ),
      );
    return key;
  }

  private list(listEl: Element, base: ParagraphProps, level: number) {
    const ordered = listEl.tagName === "OL";
    const task = listEl.classList.contains("task-list");
    const instance = ++this.listInstance;
    const reference = task ? undefined : this.listReference(listEl, level);
    // Paragraphs after an item's first line up with its text
    const wordIndent = task ? undefined : listWordIndent(listEl);
    for (const li of Array.from(listEl.children)) {
      if (li.tagName !== "LI") continue;
      const itemProps: ParagraphProps = {
        ...this.paragraphProps(li, base),
        bullet: undefined,
        numbering: undefined,
      };
      if (task)
        itemProps.indentLeft = (itemProps.indentLeft ?? 0) + 360 * (level + 1);
      else if (reference) itemProps.numbering = { level, instance, reference };
      else if (ordered) itemProps.numbering = { level, instance };
      else itemProps.bullet = level;

      const inlineNodes: Node[] = [];
      let first = true;
      const flushItem = () => {
        if (!inlineNodes.length && !first) return;
        const children: ParagraphChild[] = [];
        for (const n of inlineNodes)
          this.inline(n, base.runFormat ?? {}, children);
        inlineNodes.length = 0;
        const props = first
          ? itemProps
          : {
              ...itemProps,
              bullet: undefined,
              numbering: undefined,
              indentLeft:
                (itemProps.indentLeft ?? 0) +
                (wordIndent?.left ?? 720 * (level + 1)),
            };
        this.blocks.push(this.makeParagraph(children, props));
        first = false;
      };
      li.childNodes.forEach((child) => {
        if (child.nodeName === "UL" || child.nodeName === "OL") {
          flushItem();
          this.list(child as Element, base, level + 1);
        } else if (child.nodeType === 1 && BLOCK_TAGS.has(child.nodeName)) {
          // loose lists: <li><p>…</p></li>
          inlineNodes.push(...Array.from(child.childNodes));
          flushItem();
        } else {
          inlineNodes.push(child);
        }
      });
      if (inlineNodes.length || first) flushItem();
    }
  }

  private table(tableEl: HTMLElement) {
    const rows: TableRow[] = [];
    const trs = Array.from(tableEl.querySelectorAll("tr")).filter(
      (tr) => tr.closest("table") === tableEl,
    );
    for (const tr of trs) {
      const cells: TableCell[] = [];
      const isHeader = tr.parentElement?.tagName === "THEAD";
      for (const cell of Array.from(tr.children)) {
        if (cell.tagName !== "TD" && cell.tagName !== "TH") continue;
        const inner = new Builder(cell as HTMLElement);
        inner.images = this.images;
        inner.numberingConfigs = this.numberingConfigs;
        inner.listInstance = this.listInstance;
        inner.walk(cell, {
          runFormat: cell.tagName === "TH" ? { bold: true } : {},
        });
        this.listInstance = inner.listInstance;
        const bg = cssColorToHex(styleOf(cell, "background-color"));
        const width = styleOf(cell, "width");
        const pct = width?.endsWith("%") ? parseFloat(width) : NaN;
        cells.push(
          new TableCell({
            children: inner.blocks.length
              ? inner.blocks
              : [new Paragraph({ children: [] })],
            columnSpan: Number(cell.getAttribute("colspan")) || undefined,
            rowSpan: Number(cell.getAttribute("rowspan")) || undefined,
            shading: bg
              ? { type: ShadingType.CLEAR, fill: bg, color: "auto" }
              : undefined,
            borders: cellBordersOf(cell as HTMLElement),
            margins: cellMarginsOf(cell as HTMLElement),
            width:
              pct > 0
                ? { size: `${pct}%`, type: WidthType.PERCENTAGE }
                : undefined,
          }),
        );
      }
      // The row is as tall as its tallest cell's height says
      const height = Math.max(
        0,
        ...Array.from(tr.children).map((c) =>
          cssTwips(styleOf(c, "height") ?? ""),
        ),
      );
      if (cells.length)
        rows.push(
          new TableRow({
            children: cells,
            tableHeader: isHeader || undefined,
            ...(height > 0 && {
              height: { value: height, rule: HeightRule.ATLEAST },
            }),
          }),
        );
    }
    const place = tablePlacementOf(tableEl);
    if (rows.length)
      this.blocks.push(
        new Table({
          rows,
          // A Word table's own width and place (tablePlacementOf), else
          // the text's full width
          width: place.width
            ? { size: place.width, type: WidthType.DXA }
            : { size: place.percent ?? 100, type: WidthType.PERCENTAGE },
          ...(place.align && {
            alignment:
              place.align === "center"
                ? AlignmentType.CENTER
                : AlignmentType.RIGHT,
          }),
          ...(place.indent && {
            indent: { size: place.indent, type: WidthType.DXA },
          }),
          columnWidths: columnWidthsOf(trs[0], tableEl, place.width),
          ...(tableEl.getAttribute("data-borders") === "none" && {
            borders: NO_BORDERS,
          }),
        }),
      );
    // Word needs a paragraph between consecutive tables, and after a last one
    const next = tableEl.nextElementSibling;
    if (!next || next.tagName === "TABLE")
      this.blocks.push(new Paragraph({ children: [] }));
  }
}

/** Build a Word document from editor HTML. */
export async function htmlToDocx(
  html: string,
  title: string,
  headerFooter?: HeaderFooter,
  pageSetup?: PageSetup,
): Promise<Document> {
  const page = withPageDefaults(pageSetup);
  const parsed = new DOMParser().parseFromString(
    `<body>${html}</body>`,
    "text/html",
  );
  const builder = new Builder(parsed.body);
  await builder.preloadImages();
  builder.footnotesFrom(parsed.body);
  builder.commentsFrom(parsed.body);
  builder.walk(parsed.body, {});
  return new Document({
    title,
    footnotes: builder.footnotes,
    comments: { children: builder.comments },
    creator: "Letters",
    // Lines kept from a Word file are measured in the font, as Word does;
    // this tells the next import so (Letter's own lines are not)
    ...(/--word-line/.test(html) && {
      customProperties: [{ name: WORD_LINES, value: "font" }],
    }),
    // Same look as the editor (DocumentEditor.css): Arial 11pt, 1.15 lines
    styles: {
      default: {
        document: {
          // Body text in the document's own font (a Word file's), else
          // Letter's Arial
          run: {
            font: page.font ?? LETTER_BODY_FONT,
            size: 22,
            color: "202124",
          },
          paragraph: { spacing: { after: 160, line: 276 } },
        },
        title: { run: { font: "Arial", size: 52, color: "202124" } },
        heading1: {
          run: { font: "Arial", size: 40, bold: true, color: "202124" },
          paragraph: { spacing: { before: 400, after: 120 } },
        },
        heading2: {
          run: { font: "Arial", size: 32, bold: true, color: "202124" },
          paragraph: { spacing: { before: 360, after: 120 } },
        },
        heading3: {
          run: { font: "Arial", size: 28, bold: true, color: "434343" },
          paragraph: { spacing: { before: 320, after: 80 } },
        },
        heading4: {
          run: { font: "Arial", size: 24, bold: true, color: "666666" },
          paragraph: { spacing: { before: 280, after: 80 } },
        },
      },
    },
    numbering: {
      config: [
        ...Array.from(builder.numberingConfigs, ([reference, levels]) => ({
          reference,
          levels,
        })),
        {
          reference: "letter-ordered",
          levels: Array.from({ length: 9 }, (_, level) => ({
            level,
            format: [
              LevelFormat.DECIMAL,
              LevelFormat.LOWER_LETTER,
              LevelFormat.LOWER_ROMAN,
            ][level % 3]!,
            text: `%${level + 1}.`,
            alignment: AlignmentType.START,
            style: {
              paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } },
            },
          })),
        },
      ],
    },
    sections: await documentSections(builder, headerFooter, page, (bands) => [
      {
        properties: {
          page: {
            // Portrait sizes: docx turns them for landscape
            size: {
              width: twips(PAPER[page.size].width),
              height: twips(PAPER[page.size].height),
              orientation:
                page.orientation === "landscape"
                  ? PageOrientation.LANDSCAPE
                  : PageOrientation.PORTRAIT,
            },
            margin: {
              top: twips(page.margins.top),
              bottom: twips(page.margins.bottom),
              left: twips(page.margins.left),
              right: twips(page.margins.right),
              // Word's header and footer distance (its default, 1.25 cm,
              // when the document has none of its own)
              header: twips(page.headerDistance ?? 1.25),
              footer: twips(page.footerDistance ?? 1.25),
            },
          },
          titlePage:
            !!headerFooter?.differentFirstPage &&
            !isEmptyHeaderFooter(headerFooter),
        },
        ...bands,
      },
    ]),
  });
}

/**
 * The document's Word sections: one, or one per section break kept from a
 * Word file, each with its own header and footer and the same page.
 */
async function documentSections(
  builder: Builder,
  hf: HeaderFooter | undefined,
  page: ReturnType<typeof withPageDefaults>,
  section: (
    bands: Awaited<ReturnType<typeof docxHeaderFooter>> & {
      children: Block[];
    },
  ) => ISectionOptions[],
): Promise<ISectionOptions[]> {
  const width = twips(textWidth(page));
  const children = (from: number, to?: number) => {
    const blocks = builder.blocks.slice(from, to);
    return blocks.length ? blocks : [new Paragraph({ children: [] })];
  };
  const starts = builder.sectionStarts;
  const out = section({
    ...(await docxHeaderFooter(hf, width, page.font)),
    children: children(0, starts[0]?.at),
  });
  for (const [i, start] of starts.entries()) {
    const own = hf && sectionHeaderFooter(hf, start.index);
    const [next] = section({
      ...(await docxHeaderFooter(own ?? hf, width, page.font)),
      children: children(start.at, starts[i + 1]?.at),
    });
    out.push({
      ...next!,
      properties: {
        ...next!.properties,
        type: SectionType.NEXT_PAGE,
        titlePage: false,
      },
    });
  }
  return out;
}

/** Who wrote each Word comment, when, and on which text. */
async function commentInfo(arrayBuffer: ArrayBuffer) {
  const { default: JSZip } = await import("jszip");
  const zip = await JSZip.loadAsync(arrayBuffer);
  const comments = await zip.file("word/comments.xml")?.async("string");
  const main = await zip.file("word/document.xml")?.async("string");
  return comments && main ? readWordComments(comments, main) : undefined;
}

/** Word's highlight colours (w:highlight) as CSS colours. */
const HIGHLIGHTS: Record<string, string> = {
  yellow: "#ffff00",
  green: "#00ff00",
  cyan: "#00ffff",
  magenta: "#ff00ff",
  blue: "#0000ff",
  red: "#ff0000",
  darkBlue: "#000080",
  darkCyan: "#008080",
  darkGreen: "#008000",
  darkMagenta: "#800080",
  darkRed: "#800000",
  darkYellow: "#808000",
  darkGray: "#808080",
  lightGray: "#c0c0c0",
  black: "#000000",
  white: "#ffffff",
};

/** Highlighted text, as mammoth marks it, as Letter's highlight. */
function importHighlights(root: Element) {
  for (const span of Array.from(
    root.querySelectorAll<HTMLElement>("span[class^='docx-hl-']"),
  )) {
    const color = HIGHLIGHTS[span.className.slice("docx-hl-".length)];
    span.removeAttribute("class");
    if (color) span.style.backgroundColor = color;
  }
}

/**
 * Word's section breaks, marked as paragraphs of their own before mammoth
 * read the file: each becomes a page break that starts the section, which
 * shows, prints and saves with its own header and footer.
 */
function importSectionBreaks(root: Element) {
  for (const p of Array.from(root.querySelectorAll("p"))) {
    const m = SECTION_MARK.exec((p.textContent ?? "").trim());
    if (!m) continue;
    const brk = root.ownerDocument.createElement("div");
    brk.className = "page-break";
    brk.setAttribute("data-section", m[1]!);
    p.replaceWith(brk);
  }
}

/**
 * Cell fills and borderless tables, marked on each cell's first paragraph
 * before mammoth read the file (it drops both): the fill becomes the
 * cell's background, and a table with no borders in Word gets none.
 */
function importCellMarks(root: Element) {
  const walker = root.ownerDocument.createTreeWalker(root, 4);
  const marked: Text[] = [];
  for (let n = walker.nextNode(); n; n = walker.nextNode())
    if ((n as Text).data.includes("\uE004")) marked.push(n as Text);
  for (const text of marked) {
    for (const [, kind, value] of text.data.matchAll(CELL_MARK)) {
      const cell = text.parentElement?.closest<HTMLElement>("td, th");
      if (kind === "fill" && cell)
        addStyle(cell, `background-color: #${value}`);
      const border =
        /^(top|bottom|left|right)-([0-9A-F]{6})(?:-([A-Za-z]+)-(\d+))?$/.exec(
          value,
        );
      if (kind === "border" && cell && border)
        addStyle(
          cell,
          `border-${border[1]}: ${cssLine(border[3], Number(border[4] ?? 4))} #${border[2]}`,
        );
      const pad = /^(\d+)-(\d+)-(\d+)-(\d+)$/.exec(value);
      if (kind === "pad" && cell && pad)
        addStyle(
          cell,
          `padding: ${pad
            .slice(1)
            .map((t) => `${Number(t) / 20}pt`)
            .join(" ")}`,
        );
      const height = /^(\d+)-(atleast|exact)$/.exec(value);
      // A cell's height is its row's least height
      if (kind === "height" && cell && height)
        addStyle(cell, `height: ${Number(height[1]) / 20}pt`);
      if (kind === "borders" && value === "none")
        cell?.closest("table")?.setAttribute("data-borders", "none");
    }
    text.data = text.data.replace(CELL_MARK, "");
    if (!text.data) {
      const parent = text.parentElement;
      text.remove();
      // An emptied run (<strong>, <span>) that held only the mark
      if (
        parent &&
        !parent.matches("p, li, td, th, h1, h2, h3, h4, h5, h6") &&
        !parent.textContent &&
        !parent.querySelector("img, br")
      )
        parent.remove();
    }
  }
}

/** A CSS length in pt, px or cm as twips (0 when it isn't one). */
function cssTwips(value: string): number {
  const m = /^(-?[\d.]+)(pt|px|cm)$/.exec(value.trim());
  if (!m) return 0;
  const n = parseFloat(m[1]!);
  return Math.round(m[2] === "pt" ? n * 20 : m[2] === "px" ? n * 15 : n * 567);
}

/**
 * A cell's margins for Word, twips: its padding from a Word file, or what
 * Letter's cells have (DocumentEditor.css).
 */
function cellMarginsOf(cell: HTMLElement) {
  const side = (name: string) => {
    const v = styleOf(cell, `padding-${name}`);
    return v ? cssTwips(v) : undefined;
  };
  const top = side("top");
  if (top === undefined) return { top: 60, bottom: 60, left: 100, right: 100 };
  return {
    top,
    right: side("right") ?? 0,
    bottom: side("bottom") ?? 0,
    left: side("left") ?? 0,
  };
}

/**
 * One declaration added to an element's style as written, not through
 * el.style: DOMs split shorthands (border-top) into longhands there, which
 * the sanitizer doesn't keep. A property already set is replaced.
 */
function addStyle(el: Element, declaration: string) {
  const name = declaration.slice(0, declaration.indexOf(":")).trim();
  const kept = (el.getAttribute("style") ?? "")
    .split(";")
    .map((d) => d.trim())
    .filter((d) => d && d.slice(0, d.indexOf(":")).trim() !== name);
  el.setAttribute("style", [...kept, declaration].join("; "));
}

/** Word's line styles as CSS ones (thin and thick lines, doubles, dots). */
const CSS_LINES: Record<string, string> = {
  double: "double",
  triple: "double",
  thinThickSmallGap: "double",
  thickThinSmallGap: "double",
  thinThickMediumGap: "double",
  thickThinMediumGap: "double",
  thinThickLargeGap: "double",
  thickThinLargeGap: "double",
  dotted: "dotted",
  dashed: "dashed",
  dashSmallGap: "dashed",
  dotDash: "dashed",
  dotDotDash: "dashed",
};

/**
 * A Word cell line (style, size in eighths of a point) as a CSS width and
 * style. A double line needs room for its two lines and the gap.
 */
function cssLine(kind: string | undefined, eighths: number): string {
  const style = CSS_LINES[kind ?? ""] ?? "solid";
  const pt = Math.max(0.5, eighths / 8);
  return style === "double"
    ? `${Math.max(2.25, 3 * pt)}pt double`
    : `${style === "solid" && pt <= 0.75 ? "1px" : `${pt}pt`} ${style}`;
}

/**
 * Run colours and sizes, marked around each run's text before mammoth read
 * the file, as styled spans. A run's text can be cut into several text
 * nodes (line breaks, tabs), so the style carries on until its end mark.
 */
function importRunFormats(root: Element) {
  const doc = root.ownerDocument;
  const walker = doc.createTreeWalker(root, 4);
  const texts: Text[] = [];
  for (let n = walker.nextNode(); n; n = walker.nextNode())
    texts.push(n as Text);
  if (!texts.some((t) => t.data.includes("\uE006"))) return;
  type RunStyle = { color: string; size: string; font: string; looks: string };
  let style: RunStyle | null = null;
  const wrap = (node: Text, s: RunStyle) => {
    if (!node.data) return;
    const span = doc.createElement("span");
    if (s.color && s.color !== "000000") span.style.color = `#${s.color}`;
    if (s.size) span.style.fontSize = `${s.size}pt`;
    if (s.font) span.style.fontFamily = cssFontFamily(s.font);
    // What the paragraph style sets: bold, not bold, italic, capitals
    if (s.looks.includes("b")) span.style.fontWeight = "700";
    if (s.looks.includes("n")) span.style.fontWeight = "400";
    if (s.looks.includes("i")) span.style.fontStyle = "italic";
    if (s.looks.includes("c")) span.style.textTransform = "uppercase";
    if (s.looks.includes("s")) span.style.fontVariant = "small-caps";
    if (!span.getAttribute("style")) return;
    node.parentNode?.insertBefore(span, node);
    span.appendChild(node);
  };
  for (const text of texts) {
    let rest: Text | null = text;
    while (rest) {
      const node: Text = rest;
      rest = null;
      if (style) {
        const end = node.data.indexOf(RUN_END);
        if (end < 0) {
          wrap(node, style);
          break;
        }
        const after = node.splitText(end);
        after.data = after.data.slice(RUN_END.length);
        wrap(node, style);
        style = null;
        rest = after;
        continue;
      }
      const m = RUN_START.exec(node.data);
      if (!m) break;
      const inside = node.splitText(m.index);
      inside.data = inside.data.slice(m[0].length);
      style = {
        color: m[1] ?? "",
        size: m[2] ?? "",
        font: m[3] ?? "",
        looks: m[4] ?? "",
      };
      rest = inside;
    }
  }
  // Anything left over from marks mammoth split up
  for (const t of texts)
    if (/[\uE006-\uE008]/.test(t.data))
      t.data = t.data.replace(/\uE006[^\uE007]*\uE007|\uE008/g, "");
}

/** A cell's own lines (border-bottom: 1px solid #…), for tcBorders. */
function cellBordersOf(cell: HTMLElement) {
  const out: Record<
    string,
    {
      style: (typeof BorderStyle)[keyof typeof BorderStyle];
      size: number;
      color: string;
    }
  > = {};
  for (const side of ["top", "bottom", "left", "right"] as const) {
    // The shorthand as written, or its longhands (some DOMs keep only those)
    const written = new RegExp(
      `(?:^|;)\\s*border-${side}\\s*:\\s*([^;]+)`,
    ).exec(cell.getAttribute("style") ?? "")?.[1];
    const lineStyle =
      written ?? cell.style.getPropertyValue(`border-${side}-style`);
    if (!lineStyle || /\b(none|hidden)\b/.test(lineStyle)) continue;
    const color = cssColorToHex(
      written?.match(/#[0-9a-f]{6}\b|#[0-9a-f]{3}\b|rgb\([^)]*\)/i)?.[0] ??
        cell.style.getPropertyValue(`border-${side}-color`),
    );
    // Width and style: "1.5pt double", or the longhands
    const width =
      written?.match(/([\d.]+)(pt|px)/) ??
      cell.style
        .getPropertyValue(`border-${side}-width`)
        .match(/([\d.]+)(pt|px)/);
    const pt = width
      ? parseFloat(width[1]!) * (width[2] === "px" ? 0.75 : 1)
      : 0.75;
    const kind = /\b(double|dotted|dashed)\b/.exec(lineStyle)?.[1];
    out[side] = {
      style:
        kind === "double"
          ? BorderStyle.DOUBLE
          : kind === "dotted"
            ? BorderStyle.DOTTED
            : kind === "dashed"
              ? BorderStyle.DASHED
              : BorderStyle.SINGLE,
      // 1px (Letter's own thin line) is Word's ½ pt
      size:
        kind === "double"
          ? Math.max(2, Math.round((pt / 3) * 8))
          : pt <= 0.75
            ? 4
            : Math.round(pt * 8),
      color: color ?? "000000",
    };
  }
  return Object.keys(out).length ? out : undefined;
}

/** A <br> with nothing after it in its paragraph or cell. */
function isTrailingBreak(br: Element): boolean {
  for (let n: Element | null = br; n; n = n.parentElement) {
    if (/^(P|LI|TD|TH|H[1-6]|DIV|BLOCKQUOTE)$/.test(n.tagName)) return true;
    for (let s = n.nextSibling; s; s = s.nextSibling)
      if (s.nodeType === 1 || (s.textContent ?? "") !== "") return false;
  }
  return true;
}

/** A Word table with no lines (letterheads, signature blocks). */
const NO_LINE = { style: BorderStyle.NONE, size: 0, color: "auto" };
const NO_BORDERS = {
  top: NO_LINE,
  bottom: NO_LINE,
  left: NO_LINE,
  right: NO_LINE,
  insideHorizontal: NO_LINE,
  insideVertical: NO_LINE,
};

/**
 * A paragraph's own tab stop: its tabs step by that width (CSS tab-size),
 * so "Patient<tab>Jane" lines Jane up where Word does. A leader fills the
 * first tab (the one that reaches the stop) with dots, dashes or a line.
 */
function importTabStop(block: HTMLElement, points: number, leader?: string) {
  block.style.setProperty("tab-size", `${points}pt`);
  if (!leader) return;
  const doc = block.ownerDocument;
  const walker = doc.createTreeWalker(block, 4 /* NodeFilter.SHOW_TEXT */);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    const text = n as Text;
    const at = text.data.indexOf("\t");
    if (at < 0) continue;
    const tabNode = text.splitText(at);
    tabNode.splitText(1);
    const span = doc.createElement("span");
    span.className = `tab-${leader}`;
    tabNode.replaceWith(span);
    span.appendChild(tabNode);
    return;
  }
}

/**
 * Word's paragraph indents in points: left and right as margins, the first
 * line as text-indent (negative for a hanging indent). Word lets a
 * paragraph reach into the page margin with a negative indent; Letter's page
 * doesn't, so those stop at the margin.
 */
function importIndent(
  block: HTMLElement,
  left: number,
  right: number,
  firstLine: number,
) {
  if (left > 0) addStyle(block, `margin-left: ${left}pt`);
  if (right > 0) addStyle(block, `margin-right: ${right}pt`);
  // A hanging indent can't hang past the margin either
  const first = Math.max(firstLine, -Math.max(0, left));
  if (first) addStyle(block, `text-indent: ${first}pt`);
}

/**
 * Word's line spacing on a paragraph. Word measures "single" and "1.15" in
 * the font's own line (taller than its size: 1.22 for Calibri), so the CSS
 * line height is the multiple times that. Word's value stays beside it in
 * --word-line, so saving back writes the same spacing.
 */
function importLineSpacing(
  block: HTMLElement,
  line: number,
  rule: string,
  font: number,
) {
  const single = font > 0 ? font : 1.15;
  let css: string;
  if (rule === "exact") css = `${line / 20}pt`;
  else if (rule === "atleast")
    // At least this tall: a small minimum leaves single lines
    css = line / 20 >= 14 ? `${line / 20}pt` : `${single}`;
  else css = `${Math.round((line / 240) * single * 1000) / 1000}`;
  block.style.setProperty("line-height", css);
  block.style.setProperty("--word-line", `${line} ${rule}`);
}

/** A custom property saying a Letter file's lines are Word's (see tidyDocx). */
export const WORD_LINES = "LetterWordLines";

/** Letter's own space above and below each heading (DocumentEditor.css), points. */
const HEADING_SPACING: Record<string, [number, number]> = {
  H1: [20, 6],
  H2: [18, 6],
  H3: [16, 4],
  H4: [14, 4],
  H5: [14, 4],
  H6: [14, 4],
};

/** Letter's own space after a paragraph (DocumentEditor.css), points. */
const PARAGRAPH_AFTER_PT = 8;

/**
 * Each paragraph's alignment and spacing, marked on it before mammoth read
 * the file, as inline styles: centred and right-aligned figures, justified
 * text, and paragraphs with no space between them (tables of figures line
 * up row by row only then). Paragraphs that were empty in Word stay as
 * blank lines. Headings and list items keep Letter's spacing.
 */
function importParagraphFormats(root: Element) {
  const doc = root.ownerDocument;
  const walker = doc.createTreeWalker(root, 4 /* NodeFilter.SHOW_TEXT */);
  const marked: Text[] = [];
  for (let n = walker.nextNode(); n; n = walker.nextNode())
    if ((n as Text).data.includes("\uE002")) marked.push(n as Text);
  for (const text of marked) {
    const m = PARAGRAPH_MARK.exec(text.data);
    if (!m) continue;
    const [
      all,
      align,
      before,
      after,
      ownSpacing,
      tab,
      leader,
      line,
      lineRule,
      font,
      rule,
      width,
      indLeft,
      indRight,
      indFirst,
      contextual,
      markSize,
      styleSize,
    ] = m;
    text.data = text.data.replace(all, "");
    const block = text.parentElement?.closest<HTMLElement>(
      "p, h1, h2, h3, h4, h5, h6, li",
    );
    if (!block) continue;
    if (align) block.style.textAlign = align;
    if (line) importLineSpacing(block, Number(line), lineRule!, Number(font));
    if (tab && (block.tagName === "P" || block.tagName === "LI"))
      importTabStop(block, Number(tab), leader);
    // A line under the paragraph (a letterhead's rule)
    if (rule && block.tagName === "P")
      block.style.borderBottom = `${width}pt solid #${rule}`;
    if (block.tagName === "P") {
      const top = Number(before);
      const bottom = Number(after);
      if (top > 0) block.style.marginTop = `${top}pt`;
      if (bottom !== PARAGRAPH_AFTER_PT)
        block.style.marginBottom = `${Math.max(0, bottom)}pt`;
    } else if (/^H[1-6]$/.test(block.tagName)) {
      // Headings get Word's space above and below, unless it is Letter's
      // own (the spacing Letter saves its headings with)
      const top = Math.max(0, Number(before));
      const bottom = Math.max(0, Number(after));
      const own = HEADING_SPACING[block.tagName]!;
      if (top !== own[0] || bottom !== own[1]) {
        block.style.marginTop = `${top}pt`;
        block.style.marginBottom = `${bottom}pt`;
      }
    } else if (block.tagName === "LI" && contextual && !ownSpacing) {
      // Word's list styles add no space between their items ("don't add
      // space between paragraphs of the same style"), and the last item's
      // space after under the list
      block.style.marginBottom = "0pt";
      const list = block.parentElement;
      if (
        list &&
        /^(UL|OL)$/.test(list.tagName) &&
        !list.parentElement?.closest("li") &&
        block === list.lastElementChild
      )
        list.style.marginBottom = `${Math.max(0, Number(after))}pt`;
    } else if (block.tagName === "LI" && ownSpacing) {
      // A numbered clause keeps the space it sets; other items stay close
      const top = Number(before);
      const bottom = Number(after);
      if (top > 0) block.style.marginTop = `${top}pt`;
      if (bottom > 0) block.style.marginBottom = `${bottom}pt`;
      // and the space shows under its own line, above the clauses in it
      const inner = Array.from(block.children).find(
        (c) => c.tagName === "OL" || c.tagName === "UL",
      ) as HTMLElement | undefined;
      if (inner && bottom > 0) inner.style.marginTop = `${bottom}pt`;
    }
    // Word's indents, on paragraphs and headings (list items keep
    // Letter's list layout). Last, and written as text: set through the
    // CSSOM with the margins above they'd become one "margin" shorthand
    if (indLeft !== undefined && block.tagName !== "LI")
      importIndent(block, Number(indLeft), Number(indRight), Number(indFirst));
    // A paragraph that only held the mark: Word's blank line
    if (!text.data) {
      const parent = text.parentElement;
      text.remove();
      if (parent && parent !== block && !parent.textContent) parent.remove();
    }
    if (!block.textContent && !block.querySelector("img, br"))
      block.appendChild(doc.createElement("br"));
    // Word's last line is at least as tall as the paragraph mark's size,
    // and a blank line is only the mark
    if (markSize && block.tagName !== "LI")
      importMarkSize(block, Number(markSize), markSize === styleSize);
  }
}

/**
 * A paragraph's size as Word measures its lines: a blank line takes its
 * paragraph mark's size. When all its text has a size of its own, the
 * block takes the largest (Letter's 11pt would make every line as tall as
 * 11pt text) and a mark bigger than that only lifts the last line
 * (--mark-size, DocumentEditor.css), as in Word. Otherwise text without a
 * size takes the block's: the mark's when it is the style's size.
 */
function importMarkSize(block: HTMLElement, mark: number, styleMark: boolean) {
  const heading = /^H[1-6]$/.test(block.tagName);
  if (!block.textContent?.trim()) {
    if (mark !== 11 && !block.querySelector("img"))
      addStyle(block, `font-size: ${mark}pt`);
    return;
  }
  const sized = textSizes(block);
  if (sized) {
    const largest = Math.max(...sized);
    if (heading || largest !== 11) addStyle(block, `font-size: ${largest}pt`);
    if (mark > largest) addStyle(block, `--mark-size: ${mark}pt`);
  } else if (styleMark && (heading || mark !== 11))
    addStyle(block, `font-size: ${mark}pt`);
}

/** The sizes of all a block's text, in points, or undefined if some has none. */
function textSizes(block: Element): number[] | undefined {
  const walker = block.ownerDocument.createTreeWalker(block, 4);
  const sizes: number[] = [];
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (!n.textContent?.trim()) continue;
    let size: number | undefined;
    for (
      let el = n.parentElement;
      el && el !== block && size === undefined;
      el = el.parentElement
    )
      size = cssSizeToPt((el as HTMLElement).style.fontSize) || undefined;
    if (size === undefined) return undefined;
    sizes.push(size);
  }
  return sizes.length ? sizes : undefined;
}

/**
 * A paragraph or heading whose text is all one font (as Word's style or
 * its runs set it) takes that font itself, so its line is measured in it:
 * otherwise the line box is also measured in Letter's body font, and
 * mixing two makes every line a little taller than Word's.
 */
function importBlockFonts(root: Element) {
  for (const block of Array.from(
    root.querySelectorAll<HTMLElement>("p, h1, h2, h3, h4, h5, h6"),
  )) {
    if (block.style.fontFamily) continue;
    const families = new Set<string>();
    const walker = root.ownerDocument.createTreeWalker(block, 4);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      if (!n.textContent?.trim()) continue;
      let family = "";
      for (
        let el = n.parentElement;
        el && el !== block && !family;
        el = el.parentElement
      )
        family = el.style.fontFamily;
      families.add(family);
    }
    const [family] = families;
    if (families.size === 1 && family)
      addStyle(block, `font-family: ${family}`);
  }
}

/**
 * Word's column widths (percent of each table, in document order) on the
 * cells of each table's first row. Skipped when the tables don't match up.
 * When the first row joins columns (a form whose rows split the page
 * differently), every column's width also goes in a <colgroup>, since a
 * fixed-layout table only reads the first row.
 */
function importColumnWidths(root: Element, widths: number[][]) {
  const tables = Array.from(root.querySelectorAll("table"));
  if (tables.length !== widths.length) return;
  tables.forEach((table, i) => {
    const grid = widths[i]!;
    const row = table.querySelector("tr");
    if (!grid.length || !row || row.closest("table") !== table) return;
    const cells = Array.from(row.children).filter(
      (c): c is HTMLElement => c.tagName === "TD" || c.tagName === "TH",
    );
    const spans = cells.map((c) => Number(c.getAttribute("colspan")) || 1);
    if (spans.reduce((a, b) => a + b, 0) !== grid.length) return;
    let col = 0;
    cells.forEach((cell, j) => {
      const pct = grid.slice(col, col + spans[j]!).reduce((a, b) => a + b, 0);
      col += spans[j]!;
      addStyle(cell, `width: ${Math.round(pct * 10) / 10}%`);
    });
    if (spans.some((n) => n > 1)) {
      const doc = table.ownerDocument;
      const group = doc.createElement("colgroup");
      for (const pct of grid) {
        const col = doc.createElement("col");
        col.style.width = `${Math.round(pct * 100) / 100}%`;
        group.appendChild(col);
      }
      table.insertBefore(group, table.firstChild);
    }
  });
}

/** Word's number formats as Letter's list styles. */
const LIST_FORMATS: Record<string, ListStyle> = {
  decimal: "decimal",
  decimalZero: "decimal",
  lowerLetter: "lower-alpha",
  upperLetter: "upper-alpha",
  lowerRoman: "lower-roman",
  upperRoman: "upper-roman",
};

/**
 * The Letter style for a Word list level, from its number format and how
 * its first number shows: 1.1 is a clause number, (a) a letter in brackets.
 */
function listStyleFromWord(
  format: string,
  shown: string,
): ListStyle | undefined {
  if (format === "decimal" && /^\d+\)$/.test(shown)) return "decimal-paren";
  if (format === "decimal" && /^\d+(\.\d+)+$/.test(shown)) return "outline";
  if (/^\(.*\)$/.test(shown)) {
    if (format === "lowerLetter") return "lower-alpha-parens";
    if (format === "lowerRoman") return "lower-roman-parens";
  }
  return LIST_FORMATS[format];
}

/** Points per CSS pixel */
const PT_PER_PX = 0.75;

/**
 * Where a list's text starts, in points from the page margin: Letter's
 * 36px for each list it sits in, or the Word indent the list was given.
 */
function listLeft(list: Element | null): number {
  let left = 0;
  for (let el = list; el; el = el.parentElement) {
    if (el.tagName !== "OL" && el.tagName !== "UL") continue;
    const own = (el as HTMLElement).style?.paddingLeft;
    left += own ? cssPoints(own) : 36 * PT_PER_PX;
  }
  return left;
}

/** A CSS length (pt or px) in points */
function cssPoints(value: string): number {
  const n = parseFloat(value);
  if (!Number.isFinite(n)) return 0;
  return value.endsWith("px") ? n * PT_PER_PX : n;
}

/**
 * A Word list's own indents (points): its text `left` of the margin, its
 * first line `first` further (negative: the number hangs out into the
 * gap). A hanging number sits outside the text, as Letter's do; a number
 * indented past the text (clause numbers at 0.5" whose lines wrap back to
 * the margin) goes inside the first line.
 */
function importListIndent(list: Element, left: number, first: number) {
  const parent = list.parentElement?.closest("ol, ul") ?? null;
  const padding = Math.max(0, left - listLeft(parent));
  addStyle(list, `padding-left: ${padding}pt`);
  if (first >= 0) {
    addStyle(list, "list-style-position: inside");
    addStyle(list, `text-indent: ${first}pt`);
  } else {
    addStyle(list, "text-indent: 0pt");
    // How far the number hangs, kept for saving as Word
    addStyle(list, `--word-hanging: ${-first}pt`);
  }
}

/**
 * A list's Word indents (twips), when it has its own (a Word file's), or
 * undefined for Letter's: where its text starts, and its first line
 * (negative when the number hangs).
 */
export function listWordIndent(
  list: Element,
): { left: number; first: number } | undefined {
  const style = (list as HTMLElement).style;
  if (!style?.paddingLeft) return undefined;
  const inside = style.getPropertyValue("list-style-position") === "inside";
  const hanging = cssPoints(style.getPropertyValue("--word-hanging") || "0");
  const first = inside ? cssPoints(style.textIndent || "0") : -hanging;
  return {
    left: Math.round(listLeft(list) * 20),
    first: Math.round(first * 20),
  };
}

/**
 * Word's list numbers, marked on each list paragraph before mammoth read
 * the file, as each list's start and marker style: a list that carries on
 * after body text starts at 2, 3 … instead of 1 again. A mark that didn't
 * end up at the start of a list item is written out as the number.
 */
/**
 * A list number's own look as the list's CSS (the ::marker of its items
 * reads these, DocumentEditor.css): bold clause numbers, an 8pt Arial
 * number before 11pt text.
 */
export function numberLookCss(look: NumberLook): string[] {
  const css: string[] = [];
  if (look.bold !== undefined)
    css.push(`--number-weight: ${look.bold ? "bold" : "normal"}`);
  if (look.italic !== undefined)
    css.push(`--number-style: ${look.italic ? "italic" : "normal"}`);
  if (look.caps === "small") css.push("--number-caps: small-caps");
  else if (look.caps === "none") css.push("--number-caps: normal");
  if (look.size) css.push(`--number-size: ${look.size / 2}pt`);
  if (look.color) css.push(`--number-color: #${look.color.toLowerCase()}`);
  if (look.font) css.push(`--number-font: ${cssFontFamily(look.font)}`);
  return css;
}

/** The look a list's CSS gives its numbers (numberLookCss), for saving. */
export function listNumberLook(list: Element): NumberLook | undefined {
  const style = (list as HTMLElement).style;
  if (!style) return undefined;
  const get = (name: string) => style.getPropertyValue(name).trim();
  const look: NumberLook = {};
  const weight = get("--number-weight");
  if (weight) look.bold = weight === "bold";
  const italic = get("--number-style");
  if (italic) look.italic = italic === "italic";
  const caps = get("--number-caps");
  if (caps) look.caps = caps === "small-caps" ? "small" : "none";
  const size = get("--number-size");
  if (size) look.size = Math.round(cssPoints(size) * 2);
  const color = /^#([0-9a-f]{6})$/i.exec(get("--number-color"))?.[1];
  if (color) look.color = color.toUpperCase();
  const font = firstFont(get("--number-font"));
  if (font) look.font = font;
  return Object.keys(look).length ? look : undefined;
}

function importListNumbers(root: Element) {
  const doc = root.ownerDocument;
  const walker = doc.createTreeWalker(root, 4 /* NodeFilter.SHOW_TEXT */);
  const marked: Text[] = [];
  for (let n = walker.nextNode(); n; n = walker.nextNode())
    if ((n as Text).data.includes("\uE000")) marked.push(n as Text);
  const lists = new Set<Element>();
  for (const text of marked) {
    const m = LIST_MARK.exec(text.data);
    if (!m) continue;
    const [all, value, format, left, firstLine, look, shown] = m;
    const li = text.parentElement?.closest("li");
    const list = li?.parentElement;
    const first = li && list?.tagName === "OL" && list.firstElementChild === li;
    const atStart = li && (li.textContent ?? "").indexOf("\uE000") === 0;
    if (li && atStart) {
      text.data = text.data.replace(all, "");
      if (first && list && !lists.has(list)) {
        lists.add(list);
        if (Number(value) !== 1) list.setAttribute("start", value!);
        const style = listStyleFromWord(format!, shown!);
        if (style) list.setAttribute("data-style", style);
        if (left !== undefined)
          importListIndent(list, Number(left), Number(firstLine));
        if (look)
          for (const declaration of numberLookCss(readNumberLook(look)))
            addStyle(list, declaration);
      }
    } else {
      // Not a list item after all: the number as Word shows it
      text.data = text.data.replace(all, shown ? `${shown} ` : "");
    }
  }
}

/** Column widths of the tables in a .docx (none if it can't be read). */
async function documentTableWidths(
  data: ArrayBuffer,
): Promise<{ widths: number[][]; placements: TablePlacement[] }> {
  try {
    const { default: JSZip } = await import("jszip");
    const zip = await JSZip.loadAsync(data);
    const xml = await zip.file("word/document.xml")?.async("string");
    return xml
      ? { widths: tableColumnWidths(xml), placements: tablePlacements(xml) }
      : { widths: [], placements: [] };
  } catch {
    return { widths: [], placements: [] };
  }
}

/**
 * Each table's own width and where it sits (centred, right, or indented
 * from the margin), as Word's Table Properties set them. A table narrower
 * than the text no longer stretches across it. Skipped when the tables
 * don't match up.
 */
function importTablePlacements(
  root: Element,
  placements: TablePlacement[],
  wordSpacing = true,
) {
  const tables = Array.from(root.querySelectorAll("table"));
  // Word puts no space under a table (Letter's own tables have 8pt, which
  // a file Letter saved keeps): the paragraph after it starts right under
  // its last row
  for (const table of tables)
    if (wordSpacing && !table.parentElement?.closest("table"))
      addStyle(table, "margin-bottom: 0pt");
  if (tables.length !== placements.length) return;
  tables.forEach((table, i) => {
    const place = placements[i]!;
    // Tables inside a cell fill it, as Letter draws them
    if (table.parentElement?.closest("table")) return;
    if (place.width) addStyle(table, `width: ${place.width / 20}pt`);
    else if (place.percent) addStyle(table, `width: ${place.percent}%`);
    if (place.align === "center") {
      addStyle(table, "margin-left: auto");
      addStyle(table, "margin-right: auto");
    } else if (place.align === "right") {
      addStyle(table, "margin-left: auto");
      addStyle(table, "margin-right: 0pt");
    } else if (place.indent)
      addStyle(table, `margin-left: ${place.indent / 20}pt`);
  });
}

/** Where a table sits, back from its CSS (importTablePlacements), in twips. */
export function tablePlacementOf(table: Element): TablePlacement {
  const place: TablePlacement = {};
  const width = styleOf(table, "width");
  if (width?.endsWith("pt")) place.width = Math.round(parseFloat(width) * 20);
  else if (width?.endsWith("%") && parseFloat(width) < 100)
    place.percent = parseFloat(width);
  const left = styleOf(table, "margin-left");
  const right = styleOf(table, "margin-right");
  if (left === "auto" && right === "auto") place.align = "center";
  else if (left === "auto") place.align = "right";
  else if (left?.endsWith("pt") && parseFloat(left))
    place.indent = Math.round(parseFloat(left) * 20);
  return place;
}

/**
 * Each picture's size in Word, in CSS pixels, in document order: a
 * drawing's extent (EMUs) or an old VML picture's width and height.
 */
export function pictureSizes(xml: string): ([number, number] | null)[] {
  const sizes: ([number, number] | null)[] = [];
  const re = /<w:drawing\b[\s\S]*?<\/w:drawing>|<w:pict\b[\s\S]*?<\/w:pict>/g;
  for (const m of xml.matchAll(re)) {
    const part = m[0];
    if (part.startsWith("<w:drawing")) {
      if (!/<a:blip\b/.test(part)) continue;
      const ext = /<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(part);
      sizes.push(ext ? [Number(ext[1]) / 9525, Number(ext[2]) / 9525] : null);
    } else {
      if (!/<v:imagedata\b/.test(part)) continue;
      const style = /<v:shape\b[^>]*\bstyle="([^"]*)"/.exec(part)?.[1] ?? "";
      const dim = (name: string) => {
        const v = new RegExp(`${name}:\\s*([\\d.]+)(pt|in|px)`).exec(style);
        if (!v) return undefined;
        const n = Number(v[1]);
        return v[2] === "pt" ? (n * 4) / 3 : v[2] === "in" ? n * 96 : n;
      };
      const w = dim("width");
      const h = dim("height");
      sizes.push(w && h ? [w, h] : null);
    }
  }
  return sizes;
}

/**
 * Pictures at Word's size (mammoth leaves them at their own pixel size: a
 * 240px logo Word shows 1.4 cm wide). Only when every picture is matched.
 */
async function importPictureSizes(root: Element, data: ArrayBuffer) {
  let sizes: ([number, number] | null)[] = [];
  try {
    const { default: JSZip } = await import("jszip");
    const zip = await JSZip.loadAsync(data);
    const xml = await zip.file("word/document.xml")?.async("string");
    sizes = xml ? pictureSizes(xml) : [];
  } catch {
    return;
  }
  const images = Array.from(root.querySelectorAll("img"));
  if (!images.length || images.length !== sizes.length) return;
  images.forEach((img, i) => {
    const size = sizes[i];
    if (!size || img.getAttribute("width")) return;
    img.setAttribute("width", String(Math.round(size[0])));
    img.setAttribute("height", String(Math.round(size[1])));
  });
}

/** Read a .docx file into editor HTML (formatting, lists, tables, images). */
export async function docxToHtml(arrayBuffer: ArrayBuffer): Promise<string> {
  const mammoth = await import("mammoth");
  const { data: tidied, styleMap, letterMade } = await tidyDocx(arrayBuffer);
  const result = await mammoth.convertToHtml(
    // the browser build reads arrayBuffer, the Node build (tests) buffer
    {
      arrayBuffer: tidied,
      buffer: typeof Buffer !== "undefined" ? Buffer.from(tidied) : undefined,
    } as any,
    {
      styleMap: [
        "p[style-name='Title'] => p.doc-title:fresh",
        "p[style-name='Subtitle'] => p.doc-subtitle:fresh",
        "u => u",
        "strike => s",
        "comment-reference => sup",
        ...styleMap,
        ...Object.keys(HIGHLIGHTS).map(
          (color) => `highlight[color='${color}'] => span.docx-hl-${color}`,
        ),
      ],
    } as any,
  );
  // Word's footnotes, as mammoth writes them, become Letter's
  const parsed = new DOMParser().parseFromString(
    `<body>${result.value}</body>`,
    "text/html",
  );
  importMammothFootnotes(parsed.body);
  importHighlights(parsed.body);
  importSectionBreaks(parsed.body);
  importCellMarks(parsed.body);
  importRunFormats(parsed.body);
  importParagraphFormats(parsed.body);
  importBlockFonts(parsed.body);
  const tableLayout = await documentTableWidths(arrayBuffer);
  importColumnWidths(parsed.body, tableLayout.widths);
  importTablePlacements(parsed.body, tableLayout.placements, !letterMade);
  await importPictureSizes(parsed.body, arrayBuffer);
  importListNumbers(parsed.body);
  rejoinContinuedLists(parsed.body);
  keepBlankLines(parsed.body);
  importMammothComments(
    parsed.body,
    await commentInfo(arrayBuffer).catch(() => undefined),
  );
  return sanitizeHtml(parsed.body.innerHTML);
}

/**
 * A blank line between clause 1.14 and 1.15 ends the list in mammoth's
 * HTML, and 1.15 onwards comes back as a list of its own wrapped in an
 * empty bulleted item (mammoth's stand-in for clause 1). Put it, and the
 * blank lines before it, back in clause 1, so it numbers on from 1.14
 * without a stray bullet.
 */
function rejoinContinuedLists(root: Element) {
  const isBlank = (el: Element) =>
    el.tagName === "P" &&
    !el.textContent?.trim() &&
    !el.querySelector("img, input");
  for (const wrapper of Array.from(root.querySelectorAll("ul, ol"))) {
    const items = Array.from(wrapper.childNodes).filter(
      (n) => n.nodeType === 1 || n.textContent?.trim(),
    );
    const li = items[0] as Element | undefined;
    if (items.length !== 1 || li?.tagName !== "LI") continue;
    const content = Array.from(li.childNodes).filter(
      (n) => n.nodeType === 1 || n.textContent?.trim(),
    );
    const inner = content[0] as Element | undefined;
    if (content.length !== 1 || !inner || !/^(OL|UL)$/.test(inner.tagName))
      continue;
    const blanks: Element[] = [];
    let prev = wrapper.previousElementSibling;
    while (prev && isBlank(prev)) {
      blanks.unshift(prev);
      prev = prev.previousElementSibling;
    }
    if (prev?.tagName !== "OL") continue;
    const host = prev.lastElementChild;
    if (host?.tagName !== "LI") continue;
    host.append(...blanks, inner);
    wrapper.remove();
  }
}

/**
 * Empty paragraphs are blank lines in Word (an address left to fill in,
 * the space after "From"); in the editor an empty paragraph has no height,
 * so each gets the line break the editor's own blank lines have.
 */
function keepBlankLines(root: Element) {
  for (const p of Array.from(root.querySelectorAll("p"))) {
    if (!p.textContent?.trim() && !p.querySelector("img, br, input"))
      p.appendChild(root.ownerDocument.createElement("br"));
  }
}

// ---------- headers and footers ----------

/**
 * One header or footer line: left text, then tab, centre, tab, right.
 * `width` is the text width in twips.
 */
function bandParagraph(
  hf: HeaderFooter,
  band: Band,
  width: number,
  bodyFont: string = LETTER_BODY_FONT,
): Paragraph | null {
  const slots = bandSlots(hf, band);
  if (!slots.left && !slots.center && !slots.right) return null;
  // Letter's grey 9pt Arial, or the Word file's own look
  const own = band === "header" ? hf.headerLook : hf.footerLook;
  const look = own && safeLook(own);
  const style = look
    ? {
        font: look.font ?? bodyFont,
        size: Math.round((look.size ?? 11) * 2),
        color: look.color ?? "000000",
        ...(look.bold && { bold: true }),
        ...(look.italic && { italics: true }),
      }
    : { font: "Arial", size: 18, color: "5F6368" };
  const number =
    hf.pageNumberFormat === "pageOfTotal"
      ? ["Page ", PageNumber.CURRENT, " of ", PageNumber.TOTAL_PAGES]
      : [PageNumber.CURRENT];
  const runs: TextRun[] = [];
  const order: PageNumberAlign[] = ["left", "center", "right"];
  const last = Math.max(...order.map((a, i) => (slots[a] ? i : -1)));
  order.forEach((align, i) => {
    if (i > last) return;
    if (i > 0) runs.push(new TextRun({ ...style, children: [new Tab()] }));
    for (const part of slots[align] ?? []) {
      runs.push(
        "pageNumber" in part
          ? new TextRun({ ...style, children: number })
          : new TextRun({ ...style, text: part.text }),
      );
    }
  });
  return new Paragraph({
    tabStops: [
      { type: TabStopType.CENTER, position: Math.round(width / 2) },
      { type: TabStopType.RIGHT, position: width },
    ],
    children: runs,
  });
}

/** A header or footer laid out as in Word, from its HTML. */
async function bandBlocks(html: string): Promise<Block[]> {
  const parsed = new DOMParser().parseFromString(
    `<body>${html}</body>`,
    "text/html",
  );
  const builder = new Builder(parsed.body);
  await builder.preloadImages();
  builder.walk(parsed.body, {});
  return builder.blocks.length
    ? builder.blocks
    : [new Paragraph({ children: [] })];
}

/** The section's headers and footers (page 1's own for "Different first page"). */
async function docxHeaderFooter(
  hf: HeaderFooter | undefined,
  width: number,
  bodyFont?: string,
): Promise<{
  headers?: { default: Header; first?: Header };
  footers?: { default: Footer; first?: Footer };
}> {
  if (!hf || isEmptyHeaderFooter(hf)) return {};
  const line = (band: Band) => {
    const p = bandParagraph(hf, band, width, bodyFont);
    return p ? [p] : null;
  };
  const header = hf.headerHtml
    ? await bandBlocks(hf.headerHtml)
    : line("header");
  const footer = hf.footerHtml
    ? await bandBlocks(hf.footerHtml)
    : line("footer");
  const blank = () => [new Paragraph({ children: [] })];
  const first = hf.differentFirstPage;
  const firstHeader = hf.firstHeaderHtml
    ? await bandBlocks(hf.firstHeaderHtml)
    : blank();
  const firstFooter = hf.firstFooterHtml
    ? await bandBlocks(hf.firstFooterHtml)
    : blank();
  return {
    ...((header || (first && hf.firstHeaderHtml)) && {
      headers: {
        default: new Header({ children: header ?? blank() }),
        ...(first && { first: new Header({ children: firstHeader }) }),
      },
    }),
    ...((footer || (first && hf.firstFooterHtml)) && {
      footers: {
        default: new Footer({ children: footer ?? blank() }),
        ...(first && { first: new Footer({ children: firstFooter }) }),
      },
    }),
  };
}

/** What one header or footer part holds: its text and its page number. */
interface BandContent {
  text: string;
  /** Where the text sits: its tab stop, or its paragraph's alignment */
  textAlign: PageNumberAlign;
  pageNumber?: { align: PageNumberAlign; ofTotal: boolean };
}

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

// Elements and attributes by local name: Word always writes the w: and r:
// prefixes, and some DOMs (happy-dom in the tests) don't do namespaces
const elements = (
  root: { getElementsByTagName(name: string): HTMLCollectionOf<Element> },
  name: string,
): Element[] =>
  Array.from(root.getElementsByTagName("*")).filter(
    (e) => e.localName === name,
  );
const attr = (el: Element, ns: string, prefix: string, name: string) =>
  el.getAttributeNS(ns, name) ?? el.getAttribute(`${prefix}:${name}`);
const wAttr = (el: Element, name: string) => attr(el, W, "w", name);

/**
 * A part of the package as an XML document. The declaration is dropped:
 * some DOMs (happy-dom in the tests) reject python-docx's single-quoted one.
 */
function parseXml(xml: string): XMLDocument {
  return new DOMParser().parseFromString(
    xml.replace(/^\s*<\?xml[^>]*\?>/, ""),
    "application/xml",
  );
}

/** A tab stop: its kind (left, center, right …) and position in twips */
export interface TabStop {
  kind: string;
  pos: number;
}

/** The tab stops in a w:tabs element (cleared ones too, to take away) */
function tabStopsIn(parent: Element | undefined): TabStop[] {
  if (!parent) return [];
  const tabs = elements(parent, "tabs")[0];
  if (!tabs) return [];
  return elements(tabs, "tab").flatMap((t) => {
    const pos = Number(wAttr(t, "pos"));
    const kind = wAttr(t, "val") ?? "left";
    return Number.isFinite(pos) ? [{ kind, pos }] : [];
  });
}

/**
 * Each paragraph style's tab stops (styles.xml), with the ones it inherits
 * through w:basedOn: Word's Header and Footer styles put a centre stop in
 * the middle and a right stop at the margin.
 */
export function readStyleTabs(stylesXml: string): Map<string, TabStop[]> {
  const out = new Map<string, TabStop[]>();
  if (!stylesXml) return out;
  const doc = parseXml(stylesXml);
  const own = new Map<string, { stops: TabStop[]; basedOn?: string }>();
  for (const style of elements(doc, "style")) {
    const id = wAttr(style, "styleId");
    if (!id) continue;
    const pPr = Array.from(style.children).find((c) => c.localName === "pPr");
    const based = elements(style, "basedOn")[0];
    own.set(id, {
      stops: tabStopsIn(pPr),
      basedOn: (based && wAttr(based, "val")) ?? undefined,
    });
  }
  const resolve = (id: string, depth = 0): TabStop[] => {
    const style = own.get(id);
    if (!style || depth > 10) return [];
    const inherited = style.basedOn ? resolve(style.basedOn, depth + 1) : [];
    return mergeTabStops(inherited, style.stops);
  };
  for (const id of own.keys()) out.set(id, resolve(id));
  return out;
}

/** Stops set on top of inherited ones: same place replaces, clear removes */
function mergeTabStops(base: TabStop[], over: TabStop[]): TabStop[] {
  const at = new Map(base.map((s) => [s.pos, s]));
  for (const s of over) {
    if (s.kind === "clear") at.delete(s.pos);
    else at.set(s.pos, s);
  }
  return [...at.values()].sort((a, b) => a.pos - b.pos);
}

/** Where a tab stop's kind puts the text after it */
const stopAlign = (kind: string): PageNumberAlign =>
  kind === "center"
    ? "center"
    : kind === "right" || kind === "end"
      ? "right"
      : "left";

/** Read a header or footer part (header1.xml…): text, and where PAGE is. */
export function readBand(
  xml: string,
  styleTabs: Map<string, TabStop[]> = new Map(),
): BandContent {
  const doc = parseXml(xml);
  const texts: string[] = [];
  let pageNumber: BandContent["pageNumber"];
  let textAlign: PageNumberAlign = "left";
  for (const p of Array.from(elements(doc, "p"))) {
    // Pieces between tabs; a piece with a PAGE field is the page number
    const pieces: { text: string; page: boolean; total: boolean }[] = [
      { text: "", page: false, total: false },
    ];
    let inResult = false; // between a complex field's separate and end
    const visit = (el: Element) => {
      const piece = pieces[pieces.length - 1];
      if (el.namespaceURI === W) {
        switch (el.localName) {
          case "pPr":
          case "rPr":
            return;
          case "tab":
            pieces.push({ text: "", page: false, total: false });
            return;
          case "fldSimple": {
            const instr = wAttr(el, "instr") ?? "";
            if (/\bNUMPAGES\b/.test(instr)) piece.total = true;
            else if (/\bPAGE\b/.test(instr)) piece.page = true;
            return; // its text is the last computed number
          }
          case "instrText": {
            const instr = el.textContent ?? "";
            if (/\bNUMPAGES\b/.test(instr)) piece.total = true;
            else if (/\bPAGE\b/.test(instr)) piece.page = true;
            return;
          }
          case "fldChar": {
            const type = wAttr(el, "fldCharType");
            if (type === "separate") inResult = true;
            if (type === "end") inResult = false;
            return;
          }
          case "t":
            if (!inResult) piece.text += el.textContent ?? "";
            return;
        }
      }
      for (const child of Array.from(el.children)) visit(child);
    };
    visit(p);
    const jcEl = elements(p, "jc")[0];
    const jc = jcEl && wAttr(jcEl, "val");
    // A frame (Word's page number box) floats to its own side
    const frame = elements(p, "framePr")[0];
    const xAlign = frame && wAttr(frame, "xAlign");
    const side = xAlign === "outside" ? "right" : (xAlign ?? jc);
    const paragraphAlign: PageNumberAlign =
      side === "center"
        ? "center"
        : side === "right" || side === "end"
          ? "right"
          : "left";
    const tabbed = pieces.length > 1;
    // Each tab goes to the next stop: the paragraph's own on its style's.
    // With none, Letter's left, centre and right slots in turn
    const pPr = Array.from(p.children).find((c) => c.localName === "pPr");
    const styleEl = pPr && elements(pPr, "pStyle")[0];
    const styleId = styleEl && wAttr(styleEl, "val");
    const stops = mergeTabStops(
      (styleId && styleTabs.get(styleId)) || [],
      tabStopsIn(pPr),
    ).filter((s) => s.kind !== "bar" && s.kind !== "clear");
    pieces.forEach((piece, i) => {
      const stop = i > 0 ? stops[i - 1] : undefined;
      const align: PageNumberAlign = !tabbed
        ? paragraphAlign
        : i === 0
          ? "left"
          : stop
            ? stopAlign(stop.kind)
            : (["left", "center", "right"] as const)[Math.min(i, 2)];
      if (piece.page) {
        pageNumber = { align, ofTotal: piece.total };
      } else if (piece.text.trim()) {
        if (!texts.length) textAlign = align;
        texts.push(piece.text.trim());
      }
    });
  }
  return { text: texts.join(" "), textAlign, pageNumber };
}

/** Marks a page field leaves in a header's text: \uE00Bpage\uE00C. */
const FIELD_MARK = /\uE00B(page|pages)\uE00C/g;
const fieldRun = (kind: "page" | "pages", rPr: string) =>
  `<w:r>${rPr}<w:t>\uE00B${kind}\uE00C</w:t></w:r>`;
const fieldKind = (instr: string): "page" | "pages" | undefined =>
  /\bNUMPAGES\b|\bSECTIONPAGES\b/.test(instr)
    ? "pages"
    : /\bPAGE\b/.test(instr)
      ? "page"
      : undefined;

/**
 * A header or footer part with its PAGE and NUMPAGES fields as marks the
 * import turns into page number fields. Other fields keep their text.
 */
export function markPageFields(xml: string): string {
  const out = xml.replace(
    /<w:fldSimple\b([^>]*?)(?:\/>|>([\s\S]*?)<\/w:fldSimple>)/g,
    (all, attrs: string, body = "") => {
      const kind = fieldKind(/w:instr="([^"]*)"/.exec(attrs)?.[1] ?? "");
      if (!kind) return body;
      const rPr = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(body)?.[0] ?? "";
      return fieldRun(kind, rPr);
    },
  );
  // Complex fields: begin, instruction, separate, result, end
  let depth = 0;
  let instr = "";
  let rPr = "";
  let inResult = false;
  let result = "";
  return out.replace(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g, (run) => {
    // A whole field in one run: its instruction and result side by side
    if (
      !depth &&
      /w:fldCharType="begin"/.test(run) &&
      /w:fldCharType="end"/.test(run)
    ) {
      const code = Array.from(
        run.matchAll(/<w:instrText\b[^>]*>([^<]*)<\/w:instrText>/g),
        (m) => m[1],
      ).join("");
      const kind = fieldKind(code);
      if (kind)
        return fieldRun(kind, /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(run)?.[0] ?? "");
      return run.replace(
        /<w:fldChar\b[^>]*\/>|<w:instrText\b[^>]*>[^<]*<\/w:instrText>/g,
        "",
      );
    }
    const type = /<w:fldChar\b[^>]*w:fldCharType="(\w+)"/.exec(run)?.[1];
    if (type === "begin") {
      depth++;
      if (depth === 1) {
        instr = "";
        result = "";
        inResult = false;
        rPr = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(run)?.[0] ?? "";
      }
      return depth === 1 ? "" : run;
    }
    if (!depth) return run;
    if (depth > 1) {
      if (type === "end") depth--;
      if (inResult) result += run;
      return "";
    }
    if (type === "separate") {
      inResult = true;
      return "";
    }
    if (type === "end") {
      depth = 0;
      const kind = fieldKind(instr);
      return kind ? fieldRun(kind, rPr) : result;
    }
    const text = /<w:instrText\b[^>]*>([^<]*)<\/w:instrText>/.exec(run);
    if (text) instr += text[1];
    else if (inResult) result += run;
    return "";
  });
}

/**
 * A header or footer part as Letter HTML, through the same import as the
 * document (fonts, colours, tables, pictures, borders): the part becomes
 * the body of a copy of the file. Empty lines at its end are dropped.
 */
async function bandPartHtml(
  arrayBuffer: ArrayBuffer,
  path: string,
): Promise<string> {
  const { default: JSZip } = await import("jszip");
  const zip = await JSZip.loadAsync(arrayBuffer);
  const xml = await zip.file(path)?.async("string");
  const open = xml && /<w:(hdr|ftr)\b([^>]*)>/.exec(xml);
  if (!xml || !open) return "";
  const close = xml.lastIndexOf(`</w:${open[1]}>`);
  const body = markPageFields(
    xml.slice(open.index + open[0].length, close),
  ).replace(/<w:pPr>([\s\S]*?)<\/w:pPr>/g, (pPr, props: string) => {
    // A frame (Word's page number box) floats to its side: align the line
    const x = /<w:framePr\b[^>]*w:xAlign="(\w+)"/.exec(props)?.[1];
    if (!x) return pPr;
    const jc = x === "center" ? "center" : x === "left" ? "left" : "right";
    // Marked so the page view and print let the next line sit beside it
    const mark =
      jc === "center" ? "" : `<w:r><w:t>\uE00Bframe-${jc}\uE00C</w:t></w:r>`;
    return /<w:jc\b/.test(props)
      ? pPr + mark
      : `<w:pPr>${props}<w:jc w:val="${jc}"/></w:pPr>${mark}`;
  });
  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document${open[2]}><w:body>${body}</w:body></w:document>`,
  );
  const relsPath = path.replace(/([^/]+)$/, "_rels/$1.rels");
  const rels = await zip.file(relsPath)?.async("string");
  zip.file(
    "word/_rels/document.xml.rels",
    rels ??
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>',
  );
  zip.remove("word/comments.xml");
  zip.remove("word/footnotes.xml");
  const html = await docxToHtml(
    await zip.generateAsync({ type: "arraybuffer" }),
  );
  const parsed = new DOMParser().parseFromString(
    `<body>${html}</body>`,
    "text/html",
  );
  const root = parsed.body;
  // Page fields
  const walker = parsed.createTreeWalker(root, 4);
  const marked: Text[] = [];
  for (let n = walker.nextNode(); n; n = walker.nextNode())
    if ((n as Text).data.includes("\uE00B")) marked.push(n as Text);
  for (const text of marked) {
    let node: Text | null = text;
    while (node) {
      FIELD_MARK.lastIndex = 0;
      const m = FIELD_MARK.exec(node.data);
      if (!m) break;
      const field = node.splitText(m.index);
      const rest = field.splitText(m[0].length);
      const span = parsed.createElement("span");
      span.className = m[1] === "page" ? "hf-page" : "hf-pages";
      span.textContent = "1";
      field.replaceWith(span);
      node = rest;
    }
  }
  // Word frames: the paragraph floats to its side
  for (const text of marked) {
    const m = /\uE00Bframe-(left|right)\uE00C/.exec(text.data);
    if (!m) continue;
    text.data = text.data.replace(m[0], "");
    text.parentElement
      ?.closest("p, h1, h2, h3, h4, h5, h6")
      ?.classList.add(`hf-frame-${m[1]}`);
  }
  // Word ends every header with an empty paragraph
  for (
    let last = root.lastElementChild;
    last?.tagName === "P" &&
    !last.textContent?.trim() &&
    !last.querySelector("img");
    last = root.lastElementChild
  )
    last.remove();
  // Nothing left (a blank first-page header): no band
  if (!root.textContent?.trim() && !root.querySelector("img, table")) return "";
  return sanitizeHtml(root.innerHTML);
}

/**
 * Whether a band needs Word's layout to look right: more than one line, a
 * picture, a table or a rule. One line of text keeps Letter's own band.
 */
function isRichBand(html: string): boolean {
  if (/<(img|table)\b|border-bottom/.test(html)) return true;
  const blocks = html.match(/<(p|h[1-6]|li)\b[^>]*>[\s\S]*?<\/\1>/g) ?? [];
  const lines = blocks.filter((b) => b.replace(/<[^>]+>/g, "").trim()).length;
  return lines > 1 || /<br>(?!<\/p>)/.test(html);
}

/**
 * The header and footer of a Word file: its first section's (what page 1
 * shows), and each later section's own in `sections`, or undefined when it
 * has none Letter can show. A section without a header or footer of its
 * own carries on with the one before it, as in Word.
 */
export async function readDocxHeaderFooter(
  arrayBuffer: ArrayBuffer,
): Promise<HeaderFooter | undefined> {
  const { default: JSZip } = await import("jszip");
  const zip = await JSZip.loadAsync(arrayBuffer);
  const main = await zip.file("word/document.xml")?.async("string");
  const rels = await zip.file("word/_rels/document.xml.rels")?.async("string");
  if (!main || !rels) return undefined;
  const doc = parseXml(main);
  const sections = elements(doc, "sectPr").filter(
    (s) => s.parentElement?.localName !== "pPrChange",
  );
  if (!sections.length) return undefined;
  const relDoc = parseXml(rels);
  const targets = new Map(
    Array.from(relDoc.getElementsByTagName("Relationship")).map((r) => [
      r.getAttribute("Id"),
      r.getAttribute("Target"),
    ]),
  );
  // Each section's parts by "tag/type", carried on from the section before
  let carried = new Map<string, string>();
  const parts = sections.map((section) => {
    const own = new Map(carried);
    for (const tag of ["headerReference", "footerReference"])
      for (const ref of elements(section, tag)) {
        const target = targets.get(attr(ref, R, "r", "id"));
        if (target)
          own.set(
            `${tag}/${wAttr(ref, "type") ?? "default"}`,
            "word/" + target.replace(/^\/?(word\/)?/, ""),
          );
      }
    carried = own;
    return own;
  });
  const styleTabs = readStyleTabs(
    (await zip.file("word/styles.xml")?.async("string")) ?? "",
  );
  const bandsOf = async (index: number) => {
    const partPath = (tag: string, type: string) =>
      parts[index]!.get(`${tag}/${type}`);
    const read = async (tag: string): Promise<BandContent | undefined> => {
      const path = partPath(tag, "default");
      const xml = path && (await zip.file(path)?.async("string"));
      return xml ? readBand(xml, styleTabs) : undefined;
    };
    // Word's layout of a band, when one line of text can't show it
    const layout = async (tag: string, type: string, always = false) => {
      const path = partPath(tag, type);
      if (!path) return undefined;
      const html = await bandPartHtml(arrayBuffer, path).catch((e) => {
        console.error("Couldn't read a header or footer:", e);
        return "";
      });
      return html && (always || isRichBand(html)) ? html : undefined;
    };
    const headerHtml = await layout("headerReference", "default");
    const footerHtml = await layout("footerReference", "default");
    // A one-line band keeps Letter's line, in the file's own font
    const look = async (tag: string, rich: string | undefined) => {
      if (rich) return undefined;
      const html = await layout(tag, "default", true);
      return html ? lookFromHtml(html) : undefined;
    };
    return {
      header: await read("headerReference"),
      footer: await read("footerReference"),
      headerHtml,
      footerHtml,
      headerLook: await look("headerReference", headerHtml),
      footerLook: await look("footerReference", footerHtml),
      layout,
    };
  };
  const bands = (b: Awaited<ReturnType<typeof bandsOf>>): SectionBands => ({
    header: b.header?.text ?? "",
    footer: b.footer?.text ?? "",
    ...(b.header?.text &&
      b.header.textAlign !== "left" && { headerAlign: b.header.textAlign }),
    ...(b.footer?.text &&
      b.footer.textAlign !== "left" && { footerAlign: b.footer.textAlign }),
    ...(b.headerHtml && { headerHtml: b.headerHtml }),
    ...(b.footerHtml && { footerHtml: b.footerHtml }),
    ...((b.header?.text || b.header?.pageNumber) &&
      b.headerLook && { headerLook: b.headerLook }),
    ...((b.footer?.text || b.footer?.pageNumber) &&
      b.footerLook && { footerLook: b.footerLook }),
  });
  const first = await bandsOf(0);
  const { header, footer } = first;
  const number = header?.pageNumber
    ? { where: "header" as const, ...header.pageNumber }
    : footer?.pageNumber
      ? { where: "footer" as const, ...footer.pageNumber }
      : undefined;
  const titlePage = elements(sections[0]!, "titlePg")[0];
  const hf: HeaderFooter = {
    ...EMPTY_HEADER_FOOTER,
    ...bands(first),
    pageNumbers: number?.where ?? "none",
    pageNumberAlign: number?.align ?? "right",
    pageNumberFormat: number?.ofTotal ? "pageOfTotal" : "number",
    differentFirstPage:
      !!titlePage && !/^(0|false)$/.test(wAttr(titlePage, "val") ?? ""),
  };
  if (hf.differentFirstPage) {
    // Page 1's own band (a letterhead), as Word laid it out
    const firstHeader = await first.layout("headerReference", "first", true);
    const firstFooter = await first.layout("footerReference", "first", true);
    if (firstHeader) hf.firstHeaderHtml = firstHeader;
    if (firstFooter) hf.firstFooterHtml = firstFooter;
  }
  // Later sections (an offer letter's standard terms and signature page)
  const later: SectionBands[] = [];
  for (let i = 1; i < sections.length; i++) later.push(bands(await bandsOf(i)));
  if (later.some((b) => b.header || b.footer || b.headerHtml || b.footerHtml))
    hf.sections = later;
  return isEmptyHeaderFooter(hf) ? undefined : hf;
}

/**
 * A Word file's page setup (its last section's paper size, orientation and
 * margins), or undefined for Letter's default A4 page.
 */
export async function readDocxPageSetup(
  arrayBuffer: ArrayBuffer,
): Promise<PageSetup | undefined> {
  const { default: JSZip } = await import("jszip");
  const zip = await JSZip.loadAsync(arrayBuffer);
  const main = await zip.file("word/document.xml")?.async("string");
  if (!main) return undefined;
  const doc = parseXml(main);
  const sections = elements(doc, "sectPr");
  const section = sections[sections.length - 1];
  const pgSz = section && elements(section, "pgSz")[0];
  const pgMar = section && elements(section, "pgMar")[0];
  const num = (el: Element | undefined, name: string) => {
    const v = el && wAttr(el, name);
    return v ? Number(v) : undefined;
  };
  let setup = withPageDefaults(undefined);
  if (pgSz || pgMar) {
    const fromFile = pageSetupFromTwips(
      {
        w: num(pgSz, "w"),
        h: num(pgSz, "h"),
        orient: pgSz && wAttr(pgSz, "orient"),
      },
      {
        top: num(pgMar, "top"),
        bottom: num(pgMar, "bottom"),
        left: num(pgMar, "left"),
        right: num(pgMar, "right"),
        header: num(pgMar, "header"),
        footer: num(pgMar, "footer"),
      },
    );
    if (!marginsError(fromFile)) setup = fromFile;
  }
  // The font body text takes where a run sets none
  const theme = readThemeFonts(
    (await zip.file("word/theme/theme1.xml")?.async("string")) ?? "",
  );
  const stylesXml = await zip.file("word/styles.xml")?.async("string");
  setup = withDocumentFont(setup, documentFont(stylesXml, theme));
  return isDefaultPageSetup(setup) ? undefined : setup;
}

/** What Letter keeps of a Word file besides its text. */
export interface DocxExtras {
  headerFooter?: HeaderFooter;
  pageSetup?: PageSetup;
}

/**
 * A Word file as a Letter document: its HTML, its header and footer and
 * its page setup.
 */
export async function docxToDocument(
  arrayBuffer: ArrayBuffer,
): Promise<{ content: string } & DocxExtras> {
  const [content, headerFooter, pageSetup] = await Promise.all([
    docxToHtml(arrayBuffer),
    readDocxHeaderFooter(arrayBuffer).catch((e) => {
      console.error("Couldn't read the header and footer:", e);
      return undefined;
    }),
    readDocxPageSetup(arrayBuffer).catch((e) => {
      console.error("Couldn't read the page setup:", e);
      return undefined;
    }),
  ]);
  return { content, headerFooter, pageSetup };
}
