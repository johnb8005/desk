// Real Word files that Letter must open like Word does. The fixture is
// Common Paper's Independent Contractor Agreement, a Google Docs export
// (see test/fixtures/compat/README.md).

import { beforeAll, describe, expect, test } from "bun:test";
import { useDom } from "../../../test/dom";
import {
  docxToHtml,
  markPageFields,
  pictureSizes,
  readBand,
  readDocxHeaderFooter,
  readDocxPageSetup,
  listWordIndent,
  readStyleTabs,
} from "../editor/docx";
import { pageStyle } from "../editor/pageSetup";
import { documentFont as wordBodyFont } from "../editor/docxPackage";
import { Packer } from "docx";
import { htmlToDocx } from "../editor/docx";
import {
  bandSlots,
  EMPTY_HEADER_FOOTER,
  printCss,
  printedBands,
  printSheets,
  sheetsPageCss,
  sectionScreenCss,
} from "../editor/headerFooter";
import {
  cellBorders,
  houseStyleMap,
  houseStyles,
  ListCounter,
  formatNumber,
  readNumbering,
  readStyles,
  tableColumnWidths,
  tablePlacements,
  tidyDocumentXml,
} from "../editor/docxPackage";

import { numberMarker, type NumberStyle } from "../editor/listStyles";
import { readTableStyles, styleTables } from "../editor/tableStyles";
import { sanitizeHtml } from "../editor/html";

useDom();

const OFFER = new URL(
  "../../../test/fixtures/compat/employment-offer-letter.docx",
  import.meta.url,
);

const TAX = new URL(
  "../../../test/fixtures/compat/tax-illustrative-cases.docx",
  import.meta.url,
);

const REFERRAL = new URL(
  "../../../test/fixtures/compat/referral-letter.docx",
  import.meta.url,
);

const INVOICE = new URL(
  "../../../test/fixtures/compat/consulting-invoice.docx",
  import.meta.url,
);

const VISA = new URL(
  "../../../test/fixtures/compat/visa-application-form.docx",
  import.meta.url,
);

const CLINIC = new URL(
  "../../../test/fixtures/compat/clinic-report.docx",
  import.meta.url,
);

const SUMMARY = new URL(
  "../../../test/fixtures/compat/financial-summary.docx",
  import.meta.url,
);

const MSA = new URL(
  "../../../test/fixtures/compat/master-services-agreement.docx",
  import.meta.url,
);

const STATUTES = new URL(
  "../../../test/fixtures/compat/association-statutes.docx",
  import.meta.url,
);

const MINUTES = new URL(
  "../../../test/fixtures/compat/board-minutes.docx",
  import.meta.url,
);

const FIXTURE = new URL(
  "../../../test/fixtures/compat/independent-contractor-agreement.docx",
  import.meta.url,
);

const W =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

const STYLES = `<w:styles ${W}>
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:rPr><w:b w:val="1"/><w:sz w:val="28"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:rPr><w:b/></w:rPr></w:style>
</w:styles>`;

const NUMBERING = `<w:numbering ${W}>
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/><w:rPr><w:b w:val="0"/></w:rPr></w:lvl>
    <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%3)"/><w:suff w:val="space"/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride></w:num>
</w:numbering>`;

const para = (style: string, ilvl: number | null, run: string) =>
  `<w:p><w:pPr><w:pStyle w:val="${style}"/>${
    ilvl === null
      ? ""
      : `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr>`
  }</w:pPr><w:r>${run}</w:r></w:p>`;

describe("Word numbering", () => {
  test("numbers are formatted like Word's", () => {
    expect(formatNumber(3, "lowerLetter")).toBe("c");
    expect(formatNumber(28, "lowerLetter")).toBe("bb");
    expect(formatNumber(14, "upperRoman")).toBe("XIV");
    expect(formatNumber(7, "decimalZero")).toBe("07");
  });

  test("levels count, restart and continue like Word's", () => {
    const counter = new ListCounter(readNumbering(NUMBERING));
    const n = (id: string, l: number) => counter.next(id, l)?.text;
    expect(n("1", 0)).toBe("1.");
    expect(n("1", 1)).toBe("1.1");
    expect(n("1", 1)).toBe("1.2");
    expect(n("1", 2)).toBe("(a)");
    expect(n("1", 0)).toBe("2.");
    expect(n("1", 2)).toBe("(a)");
    expect(n("1", 1)).toBe("2.1");
    // A list with its own start counts on its own
    expect(n("2", 0)).toBe("5.");
    expect(counter.next("9", 0)).toBeNull();
  });
});

describe("Word's headings", () => {
  const styles = readStyles(STYLES);
  const numbering = readNumbering(NUMBERING);
  const tidy = (body: string) =>
    tidyDocumentXml(`<w:body>${body}</w:body>`, styles, numbering);
  // Without the run formats marked for the import (the headings' 14pt)
  const runs = /\uE006[^\uE007]*\uE007|\uE008/g;

  test("numbered headings get their numbers written in", () => {
    const out = tidy(
      para("Heading1", 0, "<w:t>Services</w:t>") +
        para("Heading1", 1, "<w:rPr><w:b/></w:rPr><w:t>Payment</w:t>"),
    ).replace(runs, "");
    expect(out).toContain('<w:t xml:space="preserve">1. </w:t>');
    expect(out).toContain('<w:t xml:space="preserve">1.1 </w:t>');
    expect(out).not.toContain("<w:numPr>");
    // Both stay headings: they look like headings
    expect(out.match(/w:pStyle/g)).toHaveLength(2);
  });

  test("numbering from the heading style counts too", () => {
    const out = tidy(
      para("Heading2", null, "<w:t>A</w:t>") +
        para("Heading2", null, "<w:t>B</w:t>"),
    ).replace(runs, "");
    expect(out).toContain(">1.1 <");
    expect(out).toContain(">1.2 <");
  });

  test("headings formatted as body text become body text", () => {
    const small =
      '<w:rPr><w:b w:val="0"/><w:sz w:val="16"/></w:rPr><w:t>The clause text.</w:t>';
    expect(tidy(para("Heading1", null, small))).not.toContain("w:pStyle");
    // All bold, or bigger than body text: still a heading
    const bold = '<w:rPr><w:sz w:val="16"/></w:rPr><w:t>Terms</w:t>';
    expect(tidy(para("Heading1", null, bold))).toContain("w:pStyle");
    const big = '<w:rPr><w:b w:val="0"/></w:rPr><w:t>Terms</w:t>';
    expect(tidy(para("Heading1", null, big))).toContain("w:pStyle");
    // Partly bold: body text, and what was bold through the style stays bold
    // (its 8pt size marked for the import)
    const mixed =
      '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:b w:val="0"/><w:sz w:val="16"/></w:rPr><w:t>Cap.</w:t></w:r><w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t>No liability.</w:t></w:r></w:p>';
    expect(tidy(mixed)).toBe(
      '<w:body><w:p><w:pPr></w:pPr><w:r><w:t xml:space="preserve">\uE002;0;0;l240:auto:1.15;e14:14\uE003</w:t></w:r><w:r><w:rPr><w:b w:val="0"/><w:sz w:val="16"/></w:rPr><w:t>\uE006;8\uE007Cap.\uE008</w:t></w:r><w:r><w:rPr><w:b/><w:sz w:val="16"/></w:rPr><w:t>\uE006;8\uE007No liability.\uE008</w:t></w:r></w:p></w:body>',
    );
  });

  test('"not a header" table rows lose the mark', () => {
    expect(
      tidy(
        '<w:tbl><w:tr><w:trPr><w:tblHeader w:val="0"/></w:trPr></w:tr><w:tr><w:trPr><w:tblHeader/></w:trPr></w:tr></w:tbl>',
      ),
    ).toBe(
      "<w:body><w:tbl><w:tr><w:trPr></w:trPr></w:tr><w:tr><w:trPr><w:tblHeader/></w:trPr></w:tr></w:tbl></w:body>",
    );
  });
});

describe("the independent contractor agreement", () => {
  let doc: Document;
  beforeAll(async () => {
    const html = await docxToHtml(await Bun.file(FIXTURE).arrayBuffer());
    doc = new DOMParser().parseFromString(`<body>${html}</body>`, "text/html");
  });
  const texts = (selector: string) =>
    Array.from(doc.querySelectorAll(selector), (el) =>
      (el.textContent ?? "").replace(/\s+/g, " ").trim(),
    );

  test("sections are numbered headings", () => {
    const headings = texts("h1");
    expect(headings[0]).toBe("1. Services & Restrictions");
    expect(headings).toContain("2. Payment & Taxes");
    expect(headings).toContain("4. Term & Termination");
    expect(headings).toHaveLength(10);
  });

  test("clauses are numbered paragraphs, not headings", () => {
    const paragraphs = texts("p");
    expect(
      paragraphs.some((t) => t.startsWith("1.1 Performing Services.")),
    ).toBe(true);
    expect(paragraphs.some((t) => t.startsWith("4.2 Termination."))).toBe(true);
    expect(paragraphs.some((t) => t.startsWith("a. Either party may"))).toBe(
      true,
    );
    expect(paragraphs.some((t) => t.startsWith("10.1 “Agreement” means"))).toBe(
      true,
    );
    // The liability cap stays in bold, as Word shows it
    const cap = Array.from(doc.querySelectorAll("p")).find((p) =>
      p.textContent?.startsWith("8.1"),
    );
    expect(cap?.querySelector("strong")?.textContent).toContain(
      "Under no circumstances",
    );
  });

  test("table cells are ordinary cells, not all headers", () => {
    expect(doc.querySelectorAll("th")).toHaveLength(0);
    expect(texts("td")).toContain("{services_description}");
  });

  test("fields to fill in keep their yellow highlight", () => {
    const highlighted = Array.from(
      doc.querySelectorAll<HTMLElement>("span[style*='background-color']"),
    );
    expect(highlighted.map((s) => s.textContent)).toContain(
      "{services_description}",
    );
  });
});

describe("house styles", () => {
  const styles = readStyles(`<w:styles ${W}>
    <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
    <w:style w:type="paragraph" w:styleId="Big"><w:name w:val="Firm Title"/><w:rPr><w:sz w:val="52"/></w:rPr></w:style>
    <w:style w:type="paragraph" w:styleId="Sec"><w:name w:val="Firm Section"/><w:rPr><w:b/><w:sz w:val="30"/></w:rPr></w:style>
    <w:style w:type="paragraph" w:styleId="Sub"><w:name w:val="Firm Sub"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style>
    <w:style w:type="paragraph" w:styleId="Out"><w:name w:val="Firm Part"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style>
    <w:style w:type="paragraph" w:styleId="Body"><w:name w:val="Firm Body"/><w:rPr><w:sz w:val="22"/></w:rPr></w:style>
    <w:style w:type="paragraph" w:styleId="Bold"><w:name w:val="Firm Bold"/><w:rPr><w:b/></w:rPr></w:style>
    <w:style w:type="character" w:styleId="Ch"><w:name w:val="Big Chars"/><w:rPr><w:sz w:val="60"/></w:rPr></w:style>
  </w:styles>`);

  test("map to the title and headings by outline level or by look", () => {
    expect(Object.fromEntries(houseStyles(styles))).toEqual({
      Big: "title",
      Sec: 1,
      Sub: 2,
      Out: 3,
    });
    expect(houseStyleMap(styles)).toContain(
      "p[style-name='Firm Title'] => p.doc-title:fresh",
    );
    expect(houseStyleMap(styles)).toContain(
      "p[style-name='Firm Section'] => h1:fresh",
    );
  });
});

describe("the employment offer letter", () => {
  let doc: Document;
  beforeAll(async () => {
    const html = await docxToHtml(await Bun.file(OFFER).arrayBuffer());
    doc = new DOMParser().parseFromString(`<body>${html}</body>`, "text/html");
  });

  test("keeps its title and headings", () => {
    expect(doc.querySelector(".doc-title")?.textContent).toBe(
      "Employment Offer Letter",
    );
    expect(
      Array.from(doc.querySelectorAll("h1"), (h) => h.textContent),
    ).toEqual(["Cover Terms", "Standard Terms", "Signatures"]);
  });

  test("numbers its clauses 1, 2, 3 … across the text between them", () => {
    const lists = Array.from(doc.querySelectorAll("ol"));
    expect(lists.length).toBeGreaterThan(5);
    expect(lists.map((ol) => Number(ol.getAttribute("start") ?? 1))).toEqual(
      lists.map((_, i) => i + 1),
    );
    expect(lists[1]!.textContent).toBe("Employment Type and Work Schedule");
    expect(doc.body.innerHTML).not.toContain("\uE000");
  });

  test("the numbering survives saving as Word", async () => {
    const html = doc.body.innerHTML;
    const buffer = await Packer.toBuffer(
      await htmlToDocx(html, "Offer", EMPTY_HEADER_FOOTER),
    );
    const again = await docxToHtml(
      buffer.buffer.slice(
        buffer.byteOffset,
        buffer.byteOffset + buffer.byteLength,
      ) as ArrayBuffer,
    );
    const reopened = new DOMParser().parseFromString(
      `<body>${again}</body>`,
      "text/html",
    );
    const starts = Array.from(reopened.querySelectorAll("ol"), (ol) =>
      Number(ol.getAttribute("start") ?? 1),
    );
    expect(starts.slice(0, 4)).toEqual([1, 2, 3, 4]);
  });
});

describe("the tax illustrative cases", () => {
  let doc: Document;
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      `<body>${await docxToHtml(data)}</body>`,
      "text/html",
    );
  beforeAll(async () => {
    doc = await open(await Bun.file(TAX).arrayBuffer());
  });

  /** Patrick's table: labels, then the 2006 and 2007 figures. */
  const patrick = () => {
    const table = doc.querySelectorAll("table")[0]!;
    const [labels, y2006, y2007] = Array.from(
      table.querySelectorAll("tr")[1]!.children,
    ) as HTMLElement[];
    return { table, labels: labels!, y2006: y2006!, y2007: y2007! };
  };

  test("the figures are centred, as in Word", () => {
    const { y2006, y2007, labels } = patrick();
    for (const cell of [y2006, y2007])
      for (const p of Array.from(cell.querySelectorAll("p")))
        expect(p.style.textAlign).toBe("center");
    expect(labels.querySelectorAll("p")[1]!.style.textAlign).toBe("");
  });

  test("labels line up with their figures: no space between lines, and the blank first line kept", () => {
    const { labels, y2006 } = patrick();
    const lines = Array.from(labels.querySelectorAll("p"));
    // Word's first line is empty, next to the € sign
    expect(lines[0]!.textContent).toBe("");
    expect(lines[1]!.textContent).toBe("Gross Income");
    expect(lines.length).toBe(11);
    for (const p of [...lines, ...Array.from(y2006.querySelectorAll("p"))])
      expect(p.style.marginBottom).toBe("0pt");
    expect(y2006.textContent).toContain("17,542");
    expect(doc.body.innerHTML).not.toContain("\uE002");
  });

  test("columns keep Word's widths", () => {
    const cells = Array.from(
      patrick().table.querySelector("tr")!.children,
    ) as HTMLElement[];
    expect(cells.map((c) => c.style.width)).toEqual([
      "46.7%",
      "26.7%",
      "26.7%",
    ]);
  });

  test("body text is justified, and the small bold title stays a bold line", () => {
    const intro = Array.from(doc.querySelectorAll("p")).find((p) =>
      p.textContent?.startsWith("These cases deal"),
    )!;
    expect(intro.style.textAlign).toBe("justify");
    expect(doc.querySelector(".doc-title")).toBeNull();
    const title = Array.from(doc.querySelectorAll("p")).find(
      (p) => p.textContent === "(V) ILLUSTRATIVE CASES",
    )!;
    expect(title.querySelector("strong")).not.toBeNull();
  });

  test("alignment, spacing and widths survive saving as Word", async () => {
    const buffer = await Packer.toBuffer(
      await htmlToDocx(doc.body.innerHTML, "Tax", EMPTY_HEADER_FOOTER),
    );
    doc = await open(
      buffer.buffer.slice(
        buffer.byteOffset,
        buffer.byteOffset + buffer.byteLength,
      ) as ArrayBuffer,
    );
    const { y2006, labels, table } = patrick();
    expect(y2006.querySelector("p")!.style.textAlign).toBe("center");
    expect(labels.querySelector("p")!.style.marginBottom).toBe("0pt");
    const widths = Array.from(table.querySelector("tr")!.children, (c) =>
      parseFloat((c as HTMLElement).style.width),
    );
    expect(widths[0]).toBeCloseTo(46.7, 0);
    expect(widths[1]).toBeCloseTo(26.7, 0);
  });
});

describe("table column widths", () => {
  test("from each table's grid, a table inside a cell after its parent", () => {
    const xml =
      '<w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="1000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tbl><w:tblGrid><w:gridCol w:w="500"/><w:gridCol w:w="500"/></w:tblGrid><w:tr/></w:tbl></w:tc></w:tr></w:tbl></w:body>';
    expect(tableColumnWidths(xml)).toEqual([
      [75, 25],
      [50, 50],
    ]);
  });
});

describe("the GP referral letter", () => {
  let doc: Document;
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      `<body>${await docxToHtml(data)}</body>`,
      "text/html",
    );
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;
  const cellOf = (text: string) =>
    Array.from(doc.querySelectorAll<HTMLElement>("td")).find(
      (td) => td.textContent?.trim() === text,
    )!;
  beforeAll(async () => {
    doc = await open(await Bun.file(REFERRAL).arrayBuffer());
  });

  test("the first page's letterhead is page 1's header, in a table without lines", async () => {
    const hf = (await readDocxHeaderFooter(
      await Bun.file(REFERRAL).arrayBuffer(),
    ))!;
    expect(hf.differentFirstPage).toBe(true);
    const head = new DOMParser().parseFromString(
      `<body>${hf.firstHeaderHtml}</body>`,
      "text/html",
    );
    // The header's empty first line, then its table
    const letterhead = head.querySelector("table")!;
    expect(letterhead.previousElementSibling?.textContent).toBe("");
    expect(letterhead.getAttribute("data-borders")).toBe("none");
    expect(letterhead.textContent).toContain("Riverside Family Practice");
    expect(letterhead.textContent).toContain("reception@riverside.example");
    const name = Array.from(head.querySelectorAll<HTMLElement>("span")).find(
      (s) => s.textContent === "Riverside Family Practice",
    )!;
    expect(name.style.color).toBe("#1F3A5F");
    expect(name.style.fontSize).toBe("16pt");
    // Later pages keep their one line, and the letter starts with its date
    expect(hf.header).toBe("Riverside Family Practice — referral (continued)");
    expect(hf.headerHtml).toBeUndefined();
    expect(doc.body.firstElementChild!.textContent).toBe("14 March 2026");
    // The tables in the letter itself keep their style's lines, on their cells
    expect(cellOf("Patient").style.getPropertyValue("border-top-style")).toBe(
      "solid",
    );
  });

  test("no marks are left in the letter", () => {
    expect(doc.body.innerHTML).not.toMatch(/[\uE004-\uE008]/);
  });

  test("shaded cells keep their fill, and white text on the dark header", () => {
    expect(cellOf("Patient").style.backgroundColor).toBe("#DCE6F1");
    expect(
      cellOf("Mr Thomas Example (date of birth 02/07/1958)").style
        .backgroundColor,
    ).toBe("");
    const test = cellOf("Test");
    expect(test.style.backgroundColor).toBe("#1F3A5F");
    expect(test.querySelector<HTMLElement>("span")!.style.color).toBe(
      "#FFFFFF",
    );
  });

  test("Table Grid's paragraphs have no space after; blank lines stay", () => {
    expect(cellOf("Patient").querySelector("p")!.style.marginBottom).toBe(
      "0pt",
    );
    // Body text keeps the template's 10pt after
    const dear = Array.from(doc.querySelectorAll<HTMLElement>("p")).find(
      (p) => p.textContent === "Dear Dr Okafor,",
    )!;
    expect(dear.style.marginBottom).toBe("10pt");
    // The empty paragraph after the reference table, a blank line in Word
    const after = doc.querySelectorAll("table")[0]!.nextElementSibling!;
    expect(after.tagName).toBe("P");
    expect(after.textContent).toBe("");
  });

  test("fills, colours and the letterhead survive saving as Word", async () => {
    const hf = (await readDocxHeaderFooter(
      await Bun.file(REFERRAL).arrayBuffer(),
    ))!;
    const buffer = await Packer.toBuffer(
      await htmlToDocx(doc.body.innerHTML, "Referral", hf),
    );
    const again = (await readDocxHeaderFooter(bytes(buffer)))!;
    expect(again.differentFirstPage).toBe(true);
    expect(again.firstHeaderHtml).toContain('data-borders="none"');
    expect(again.firstHeaderHtml).toContain("Riverside Family Practice");
    expect(again.firstHeaderHtml).toContain("color: #1F3A5F");
    expect(again.header).toBe(
      "Riverside Family Practice — referral (continued)",
    );
    doc = await open(bytes(buffer));
    expect(cellOf("Patient").style.backgroundColor).toBe("#DCE6F1");
    expect(cellOf("Test").querySelector<HTMLElement>("span")!.style.color).toBe(
      "#FFFFFF",
    );
  });
});

describe("each Word section's own header and footer", () => {
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;
  const breaks = (html: string) => {
    const body = new DOMParser().parseFromString(
      `<body>${html}</body>`,
      "text/html",
    ).body;
    return Array.from(
      body.querySelectorAll<HTMLElement>(".page-break[data-section]"),
    ).map((b) => ({
      section: b.getAttribute("data-section"),
      next: b.nextElementSibling?.textContent?.trim().slice(0, 30),
    }));
  };

  test("the offer letter starts with its cover terms, then its standard terms and signature page", async () => {
    const data = await Bun.file(OFFER).arrayBuffer();
    const hf = (await readDocxHeaderFooter(data))!;
    // Page 1 shows the first section's header, not the last one's
    expect(hf.header).toBe("Cover Terms (California)");
    expect(hf.sections?.map((s) => s.header)).toEqual([
      "Standard Terms (California)",
      "Signature Page (California)",
    ]);
    // Each section has its own footer, with the page number
    expect(hf.pageNumbers).toBe("footer");
    expect(hf.sections?.[1]?.footer).toContain("OpenAgreements");
    // The section breaks start the next section on a new page
    const html = await docxToHtml(data);
    expect(breaks(html).map((b) => b.section)).toEqual(["1", "2"]);
    expect(html).not.toMatch(/[\uE004\uE005]/);
  });

  test("the contractor agreement's terms carry on with the first section's footer", async () => {
    const data = await Bun.file(FIXTURE).arrayBuffer();
    const hf = (await readDocxHeaderFooter(data))!;
    expect(hf.header).toBe("SOW");
    expect(hf.sections).toHaveLength(1);
    expect(hf.sections![0]!.header).toBe("TERMS AND CONDITIONS");
    // Section 2 has no footer of its own: Word keeps section 1's
    expect(hf.sections![0]!.footer).toBe(hf.footer);
    expect(hf.footer).toContain("Common Paper");
    expect(breaks(await docxToHtml(data)).map((b) => b.section)).toEqual(["1"]);
  });

  test("printing puts each section's header on its own pages", async () => {
    const hf = (await readDocxHeaderFooter(
      await Bun.file(OFFER).arrayBuffer(),
    ))!;
    // Headers as one line of text (Word's layout prints in sheets, below)
    const css = printCss({
      ...hf,
      headerHtml: undefined,
      sections: hf.sections?.map((s) => ({ ...s, headerHtml: undefined })),
    });
    expect(css).toContain('"Cover Terms (California)"');
    expect(css).toMatch(
      /@page letter-section-2 \{[^}]*"Signature Page \(California\)"/,
    );
    expect(css).toContain(
      '.page-break[data-section="2"] ~ * { page: letter-section-2; }',
    );
    // On screen each section break shows the header of the page it starts
    expect(sectionScreenCss(hf)).toContain(
      '.page-break[data-section="1"]::before { content: "Standard Terms (California)"',
    );
  });

  test("sections, their headers and their footers survive saving as Word", async () => {
    const data = await Bun.file(OFFER).arrayBuffer();
    const hf = (await readDocxHeaderFooter(data))!;
    const html = await docxToHtml(data);
    const buffer = await Packer.toBuffer(
      await htmlToDocx(html, "Offer letter", hf),
    );
    const again = (await readDocxHeaderFooter(bytes(buffer)))!;
    expect(again.header).toBe("Cover Terms (California)");
    expect(again.sections?.map((s) => s.header)).toEqual([
      "Standard Terms (California)",
      "Signature Page (California)",
    ]);
    expect(again.sections?.[1]?.footer).toBe(hf.sections?.[1]?.footer);
    const reopened = breaks(await docxToHtml(bytes(buffer)));
    expect(reopened.map((b) => b.section)).toEqual(["1", "2"]);
    expect(reopened.map((b) => b.next)).toEqual(
      breaks(html).map((b) => b.next),
    );
  });
});

describe("the association statutes", () => {
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;

  test("the footer keeps its centred title and its page number on the right", async () => {
    const hf = await readDocxHeaderFooter(
      await Bun.file(STATUTES).arrayBuffer(),
    );
    expect(hf).toMatchObject({
      footer: "Estatutos do Conselho Nacional da Indústria do Golfe",
      footerAlign: "center",
      pageNumbers: "footer",
      // The number sits in a frame floated right, not in a right-aligned paragraph
      pageNumberAlign: "right",
      differentFirstPage: true,
    });
    expect(bandSlots(hf!, "footer")).toEqual({
      center: [
        { text: "Estatutos do Conselho Nacional da Indústria do Golfe" },
      ],
      right: [{ pageNumber: true }],
    });
  });

  test("the footer survives a round trip through Word", async () => {
    const hf = (await readDocxHeaderFooter(
      await Bun.file(STATUTES).arrayBuffer(),
    ))!;
    const buffer = await Packer.toBuffer(
      await htmlToDocx("<p>Artigo Primeiro</p>", "Estatutos", hf),
    );
    expect(await readDocxHeaderFooter(bytes(buffer))).toMatchObject({
      footer: hf.footer,
      footerAlign: "center",
      pageNumbers: "footer",
      pageNumberAlign: "right",
    });
  });

  test("lettered items keep the tab after a), b) and c)", async () => {
    const html = await docxToHtml(await Bun.file(STATUTES).arrayBuffer());
    expect(html).toContain("a)\tMembros ordinários");
    expect(html).toContain("b)\tMembros associados");
    expect(html).toContain("c)\tMembros honorários");
  });

  test("a left-aligned footer stays left", () => {
    expect(
      readBand(
        `<w:ftr ${W}><w:p><w:r><w:t>Confidential</w:t></w:r></w:p></w:ftr>`,
      ).textAlign,
    ).toBe("left");
    expect(
      readBand(
        `<w:ftr ${W}><w:p><w:r><w:tab/><w:t>Draft</w:t></w:r></w:p></w:ftr>`,
      ).textAlign,
    ).toBe("center");
  });
});

describe("the consulting invoice", () => {
  let doc: Document;
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      `<body>${await docxToHtml(data)}</body>`,
      "text/html",
    );
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;
  const paragraph = (text: string) =>
    Array.from(doc.querySelectorAll("p")).find((p) => p.textContent === text)!;
  beforeAll(async () => {
    doc = await open(await Bun.file(INVOICE).arrayBuffer());
  });

  test("a bare package (document.xml alone) opens", () => {
    expect(paragraph("INVOICE")).toBeTruthy();
    expect(doc.querySelectorAll("table tr").length).toBe(17);
  });

  test("the rule under every line of the table stays", () => {
    const cells = Array.from(doc.querySelectorAll<HTMLElement>("td"));
    expect(cells.length).toBe(68);
    for (const td of cells)
      expect(td.style.getPropertyValue("border-bottom")).toBe(
        "1px solid #EBE0E0",
      );
    expect(cells[0]!.style.getPropertyValue("border-top")).toBe("");
  });

  test("the blank lines under From and Bill to stay open", () => {
    for (const label of ["From", "Bill to"]) {
      const blank = [
        paragraph(label).nextElementSibling!,
        paragraph(label).nextElementSibling!.nextElementSibling!,
      ];
      for (const p of blank) {
        expect(p.tagName).toBe("P");
        expect(p.textContent!.trim()).toBe("");
        expect(p.querySelector("br")).toBeTruthy();
      }
    }
  });

  test("rules and blank lines survive saving as Word", async () => {
    const buffer = await Packer.toBuffer(
      await htmlToDocx(doc.body.innerHTML, "Invoice", EMPTY_HEADER_FOOTER),
    );
    const again = await open(bytes(buffer));
    expect(
      again
        .querySelector<HTMLElement>("td")!
        .style.getPropertyValue("border-bottom"),
    ).toBe("1px solid #EBE0E0");
    // Each blank line is one empty paragraph, not a paragraph and a break
    const from = Array.from(again.querySelectorAll("p")).find(
      (p) => p.textContent === "From",
    )!;
    for (const p of [
      from.nextElementSibling!,
      from.nextElementSibling!.nextElementSibling!,
    ]) {
      expect(p.textContent!.trim()).toBe("");
      expect(p.querySelectorAll("br").length).toBe(1);
    }
    expect(
      from.nextElementSibling!.nextElementSibling!.nextElementSibling!
        .textContent,
    ).toBe("Bill to");
  });

  test("cell lines: sides, start and end, automatic colour, none", () => {
    expect(
      cellBorders(
        '<w:tcBorders><w:top w:val="single" w:color="auto"/><w:start w:val="single" w:color="1f3a5f"/><w:bottom w:val="nil"/></w:tcBorders>',
      ),
    ).toEqual(["top-000000-single-4", "left-1F3A5F-single-4"]);
    expect(cellBorders('<w:shd w:fill="EEEEEE"/>')).toEqual([]);
  });
});

describe("the master services agreement", () => {
  let doc: Document;
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      `<body>${await docxToHtml(data)}</body>`,
      "text/html",
    );
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;
  // The clause number an item shows, as the editor's CSS draws it
  const clauseNumber = (li: Element): string => {
    const list = li.parentElement!;
    const items = Array.from(list.children).filter((c) => c.tagName === "LI");
    const n = Number(list.getAttribute("start") ?? 1) + items.indexOf(li);
    const parents: number[] = [];
    for (let up = list.parentElement; up; up = up.parentElement) {
      if (up.tagName !== "LI") continue;
      const outer = up.parentElement!;
      const siblings = Array.from(outer.children).filter(
        (c) => c.tagName === "LI",
      );
      parents.unshift(
        Number(outer.getAttribute("start") ?? 1) + siblings.indexOf(up),
      );
    }
    const style = list.getAttribute("data-style") as NumberStyle;
    return numberMarker(style ?? "decimal", n, parents);
  };
  const item = (d: Document, start: string) =>
    Array.from(d.querySelectorAll("li")).find((li) =>
      li.textContent!.trimStart().startsWith(start),
    )!;
  beforeAll(async () => {
    doc = await open(await Bun.file(MSA).arrayBuffer());
  });

  test("clauses number 1.1, 1.2 under clause 1, then (a), (b)", () => {
    expect(clauseNumber(item(doc, "DEFINITIONS."))).toBe("1.");
    expect(clauseNumber(item(doc, "“Access Protocols”"))).toBe("1.1");
    expect(clauseNumber(item(doc, "“Integration Tools”"))).toBe("1.12");
    expect(clauseNumber(item(doc, "LIMITATION OF LIABILITY."))).toBe("7.");
    expect(clauseNumber(item(doc, "Amount of Damages."))).toBe("7.2");
    expect(clauseNumber(item(doc, "General. EXCEPT"))).toBe("(a)");
    expect(clauseNumber(item(doc, "Outputs. COMPANY"))).toBe("(b)");
  });

  test("a blank line inside the definitions doesn't restart them", () => {
    // 1.15 comes after an empty paragraph, and stays in clause 1
    expect(clauseNumber(item(doc, "“Order” or “Order Form”"))).toBe("1.15");
    expect(doc.querySelector("ul")).toBeNull();
  });

  test("each clause keeps Word's 12pt space after it", () => {
    const clause = item(doc, "“Access Protocols”") as HTMLElement;
    expect(clause.style.marginBottom).toBe("12pt");
    // and under the heading line of a clause with clauses in it
    const definitions = item(doc, "DEFINITIONS.");
    const inner = definitions.querySelector("ol") as HTMLElement;
    expect(inner.style.marginTop).toBe("12pt");
  });

  test("clause numbers survive saving as Word", async () => {
    const buffer = await Packer.toBuffer(
      await htmlToDocx(doc.body.innerHTML, "MSA", EMPTY_HEADER_FOOTER),
    );
    const again = await open(bytes(buffer));
    expect(clauseNumber(item(again, "“Integration Tools”"))).toBe("1.12");
    expect(clauseNumber(item(again, "“Order” or “Order Form”"))).toBe("1.15");
    expect(clauseNumber(item(again, "Amount of Damages."))).toBe("7.2");
    expect(clauseNumber(item(again, "Outputs. COMPANY"))).toBe("(b)");
  });
});

describe("the visa application form", () => {
  let doc: Document;
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      `<body>${await docxToHtml(data)}</body>`,
      "text/html",
    );
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;
  // The styled run around a piece of text
  const run = (d: Document, text: string) =>
    Array.from(d.querySelectorAll<HTMLElement>("span")).find((s) =>
      s.textContent!.includes(text),
    )!;
  const formTable = (d: Document) =>
    Array.from(d.querySelectorAll("table")).find((t) =>
      t.textContent!.includes("Father"),
    )!;
  beforeAll(async () => {
    doc = await open(await Bun.file(VISA).arrayBuffer());
  });

  test("text is in the document's font and size, not Letter's", () => {
    // Times New Roman from the document defaults, 10pt (no size set)
    const passport = run(doc, "Passport #");
    expect(passport.style.fontFamily).toContain("Times New Roman");
    expect(passport.style.fontSize).toBe("10pt");
    // A run's own font still wins: the consulate's letterhead is in Arial,
    // Letter's own font, so only its size is set
    const letterhead = run(doc, "CONSULADO-GERAL");
    expect(letterhead.style.fontFamily).toBe("");
    expect(letterhead.style.fontSize).toBe("10pt");
  });

  test("every column of the form keeps Word's width", () => {
    const table = formTable(doc);
    const cols = Array.from(table.querySelectorAll("colgroup > col")).map((c) =>
      parseFloat((c as HTMLElement).style.width),
    );
    expect(cols).toHaveLength(15);
    // 828 and 1080 of 10638 twips: the gap, then "Father’s:"
    expect(cols[0]).toBeCloseTo(7.78, 1);
    expect(cols[1]).toBeCloseTo(10.15, 1);
  });

  test("fonts and columns survive saving as Word", async () => {
    const buffer = await Packer.toBuffer(
      await htmlToDocx(doc.body.innerHTML, "Visa", EMPTY_HEADER_FOOTER),
    );
    const again = await open(bytes(buffer));
    const passport = run(again, "Passport #");
    expect(passport.style.fontFamily).toContain("Times New Roman");
    expect(passport.style.fontSize).toBe("10pt");
    const cols = formTable(again).querySelectorAll("colgroup > col");
    expect(cols).toHaveLength(15);
    expect(parseFloat((cols[1] as HTMLElement).style.width)).toBeCloseTo(
      10.15,
      0,
    );
  });
});

describe("the clinic report", () => {
  let doc: Document;
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      `<body>${await docxToHtml(data)}</body>`,
      "text/html",
    );
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;
  const heading = (d: Document, text: string) =>
    Array.from(d.querySelectorAll("h1, h2")).find((h) =>
      h.textContent!.includes(text),
    )!;
  const runIn = (el: Element) => el.querySelector<HTMLElement>("span")!;
  const field = (d: Document, label: string) =>
    Array.from(d.querySelectorAll<HTMLElement>("p")).find((p) =>
      p.textContent!.startsWith(label),
    )!;
  beforeAll(async () => {
    doc = await open(await Bun.file(CLINIC).arrayBuffer());
  });

  test("headings look like Word's: its blue, size and font", () => {
    // Heading 1 of the Word template the file was made from: 14pt, its blue, the theme's heading font
    const title = heading(doc, "Outpatient Clinic Report");
    expect(title.tagName).toBe("H1");
    expect(runIn(title).style.color).toBe("#365F91");
    expect(runIn(title).style.fontSize).toBe("14pt");
    expect(runIn(title).style.fontFamily).toContain("Calibri");
    // Heading 2: 13pt in a lighter blue
    const results = runIn(heading(doc, "Results"));
    expect(results.style.color).toBe("#4F81BD");
    expect(results.style.fontSize).toBe("13pt");
  });

  test("details line up on their tab stop, with dotted leaders", () => {
    for (const label of ["Patient", "Date of birth", "Hospital number"]) {
      const p = field(doc, label);
      // 4.5 cm: 2551 twips
      expect(p.style.getPropertyValue("tab-size")).toBe("127.55pt");
      const leader = p.querySelector(".tab-dot")!;
      expect(leader.textContent).toBe("\t");
    }
    // The leader survives the editor's sanitizer
    const clean = sanitizeHtml(field(doc, "Patient").outerHTML);
    expect(clean).toContain('class="tab-dot"');
    expect(clean).toContain("tab-size: 127.55pt");
  });

  test("headings and tab stops survive saving as Word", async () => {
    const buffer = await Packer.toBuffer(
      await htmlToDocx(doc.body.innerHTML, "Clinic", EMPTY_HEADER_FOOTER),
    );
    const again = await open(bytes(buffer));
    const title = runIn(heading(again, "Outpatient Clinic Report"));
    expect(title.style.color).toBe("#365F91");
    expect(title.style.fontSize).toBe("14pt");
    const p = field(again, "Seen by");
    expect(p.style.getPropertyValue("tab-size")).toBe("127.55pt");
    expect(p.querySelector(".tab-dot")).not.toBeNull();
  });
});

describe("the clinic report's header and footer", () => {
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;
  const html = (s: string) =>
    new DOMParser().parseFromString(`<body>${s}</body>`, "text/html").body;

  test("the header keeps its logo, both lines and the rule under them", async () => {
    const hf = (await readDocxHeaderFooter(
      await Bun.file(CLINIC).arrayBuffer(),
    ))!;
    const head = html(hf.headerHtml!);
    const logo = head.querySelector("img")!;
    // 1.4 cm wide in Word, not the picture's own 240 pixels
    expect(Number(logo.getAttribute("width"))).toBe(53);
    expect(head.textContent).toContain("Northgate Hospital");
    const lines = head.querySelectorAll("p");
    expect(lines).toHaveLength(2);
    expect(lines[0]!.querySelector<HTMLElement>("span")!.style.color).toBe(
      "#006D77",
    );
    expect(lines[1]!.style.borderBottomStyle).toBe("solid");
    expect(lines[1]!.style.borderBottomColor).toBe("#006D77");
  });

  test("the footer keeps its two lines and Page X of Y", async () => {
    const hf = (await readDocxHeaderFooter(
      await Bun.file(CLINIC).arrayBuffer(),
    ))!;
    const foot = html(hf.footerHtml!);
    expect(foot.querySelectorAll("p")).toHaveLength(2);
    expect(foot.querySelector(".hf-page")).not.toBeNull();
    expect(foot.querySelector(".hf-pages")).not.toBeNull();
    expect(foot.querySelectorAll("p")[1]!.style.textAlign).toBe("right");
  });

  test("both survive saving as Word", async () => {
    const hf = (await readDocxHeaderFooter(
      await Bun.file(CLINIC).arrayBuffer(),
    ))!;
    const buffer = await Packer.toBuffer(
      await htmlToDocx("<p>Report</p>", "Clinic", hf),
    );
    const again = (await readDocxHeaderFooter(bytes(buffer)))!;
    const head = html(again.headerHtml!);
    expect(Number(head.querySelector("img")!.getAttribute("width"))).toBe(53);
    expect(head.querySelectorAll("p")[1]!.style.borderBottomStyle).toBe(
      "solid",
    );
    const foot = html(again.footerHtml!);
    expect(foot.querySelector(".hf-page")).not.toBeNull();
    expect(foot.querySelector(".hf-pages")).not.toBeNull();
    expect(foot.textContent).toContain("Confidential: patient information");
  });
});

describe("header parts", () => {
  test("PAGE and NUMPAGES fields become marks, other fields keep their text", () => {
    const run = (inner: string) => `<w:r>${inner}</w:r>`;
    const xml =
      run('<w:fldChar w:fldCharType="begin"/>') +
      run('<w:instrText xml:space="preserve"> PAGE </w:instrText>') +
      run('<w:fldChar w:fldCharType="separate"/>') +
      run("<w:t>3</w:t>") +
      run('<w:fldChar w:fldCharType="end"/>') +
      '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>9</w:t></w:r></w:fldSimple>' +
      run(
        '<w:fldChar w:fldCharType="begin"/><w:instrText> DATE </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>1 May</w:t><w:fldChar w:fldCharType="end"/>',
      );
    const out = markPageFields(xml);
    expect(out).toContain("\uE00Bpage\uE00C");
    expect(out).toContain("\uE00Bpages\uE00C");
    expect(out).not.toContain(">3<");
    expect(out).toContain("1 May");
    expect(out).not.toContain("instrText");
  });

  test("pictures take Word's size", () => {
    expect(
      pictureSizes(
        '<w:drawing><wp:inline><wp:extent cx="952500" cy="476250"/><a:blip r:embed="x"/></wp:inline></w:drawing>' +
          '<w:pict><v:shape style="width:72pt;height:36pt"><v:imagedata r:id="y"/></v:shape></w:pict>',
      ),
    ).toEqual([
      [100, 50],
      [96, 48],
    ]);
  });
});

describe("the financial summary: Word table styles", () => {
  let doc: Document;
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      `<body>${await docxToHtml(data)}</body>`,
      "text/html",
    );
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;
  const cell = (d: Document, text: string) =>
    Array.from(d.querySelectorAll<HTMLElement>("td, th")).find(
      (c) => c.textContent!.trim() === text,
    )!;
  const side = (c: HTMLElement, s: string) =>
    [
      c.style.getPropertyValue(`border-${s}-style`),
      c.style.getPropertyValue(`border-${s}-color`).toUpperCase(),
    ].join(" ");
  const bold = (c: HTMLElement) => !!c.querySelector("strong, b");
  beforeAll(async () => {
    doc = await open(await Bun.file(SUMMARY).arrayBuffer());
  });

  test("header rows take their style's fill, colour and bold", () => {
    // Medium Shading 1 Accent 1: a blue header with white bold text
    const q3 = cell(doc, "Q3 2026");
    expect(q3.style.backgroundColor.toUpperCase()).toBe("#4F81BD");
    expect(bold(q3)).toBe(true);
    expect(q3.querySelector<HTMLElement>("span")!.style.color).toBe("#FFFFFF");
    // Light List Accent 1
    expect(cell(doc, "Account").style.backgroundColor.toUpperCase()).toBe(
      "#4F81BD",
    );
  });

  test("banded rows alternate, the first column and total row are bold", () => {
    const fill = (text: string) =>
      cell(doc, text).style.backgroundColor.toUpperCase();
    expect(fill("Sales")).toBe("#D3DFEE");
    expect(fill("Cost of sales")).toBe("");
    expect(fill("Gross profit")).toBe("#D3DFEE");
    expect(bold(cell(doc, "Wages"))).toBe(true);
    expect(bold(cell(doc, "35,091"))).toBe(true);
    // Light List: banding without a first column
    expect(bold(cell(doc, "Current account"))).toBe(false);
  });

  test("lines come from the style, coloured, and only where it draws them", () => {
    // Light Grid Accent 2: red lines all round
    const box = cell(doc, "Box");
    for (const s of ["top", "left", "bottom", "right"])
      expect(side(box, s)).toBe("solid #C0504D");
    // Medium Shading 1: no lines between the body's columns
    expect(
      cell(doc, "184,320").style.getPropertyValue("border-right-style"),
    ).toBe("");
    expect(
      cell(doc, "Account").closest("table")!.getAttribute("data-borders"),
    ).toBe("none");
  });

  test("a cell's own lines win: a double total line, a thick header rule", () => {
    const total = cell(doc, "21,308");
    expect(side(total, "bottom")).toBe("double #000000");
    expect(side(total, "top")).toBe("solid #000000");
    const action = cell(doc, "Action");
    expect(side(action, "bottom")).toBe("solid #2E75B6");
    expect(action.style.getPropertyValue("border-bottom-width")).toBe("2.25pt");
    // Banding is off in the actions table: no fill
    expect(cell(doc, "Pay VAT for the quarter").style.backgroundColor).toBe("");
  });

  test("fills, lines and bold survive saving as Word", async () => {
    const buffer = await Packer.toBuffer(
      await htmlToDocx(doc.body.innerHTML, "Summary", EMPTY_HEADER_FOOTER),
    );
    const again = await open(bytes(buffer));
    expect(cell(again, "Q3 2026").style.backgroundColor.toUpperCase()).toBe(
      "#4F81BD",
    );
    expect(bold(cell(again, "Q3 2026"))).toBe(true);
    expect(side(cell(again, "21,308"), "bottom")).toBe("double #000000");
    expect(side(cell(again, "Action"), "bottom")).toBe("solid #2E75B6");
    expect(side(cell(again, "Box"), "left")).toBe("solid #C0504D");
  });
});

describe("tab stops", () => {
  const styles = readStyles(
    '<w:styles><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>',
  );
  const mark = (tabs: string) =>
    tidyDocumentXml(
      `<w:p><w:pPr><w:tabs>${tabs}</w:tabs></w:pPr><w:r><w:t>a</w:t></w:r></w:p>`,
      styles,
      readNumbering(""),
    );

  test("the first left stop and its leader are marked", () => {
    expect(
      mark(
        '<w:tab w:val="left" w:leader="underscore" w:pos="4320"/><w:tab w:val="left" w:pos="1440"/>',
      ),
    ).toContain(";t72;l240");
    expect(mark('<w:tab w:val="left" w:leader="dot" w:pos="1440"/>')).toContain(
      ";t72:dot;l240",
    );
  });

  test("centre and right stops are left to Letter's default tabs", () => {
    expect(
      mark(
        '<w:tab w:val="left" w:pos="1440"/><w:tab w:val="right" w:pos="9000"/>',
      ),
    ).not.toContain(";t");
  });

  test("Letter's own headings get no run formats", () => {
    // Heading 1 as Letter writes it: Arial 20pt bold #202124
    const own = readStyles(
      '<w:styles><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:sz w:val="40"/><w:color w:val="202124"/></w:rPr></w:style></w:styles>',
    );
    const xml = tidyDocumentXml(
      '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Notes</w:t></w:r></w:p>',
      own,
      readNumbering(""),
    );
    expect(xml).not.toContain("\uE006");
  });
});

describe("document fonts", () => {
  const styles = (defaults: string, normal = "") =>
    readStyles(
      `<w:styles><w:docDefaults><w:rPrDefault><w:rPr>${defaults}</w:rPr></w:rPrDefault></w:docDefaults>` +
        `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr>${normal}</w:rPr></w:style></w:styles>`,
      { minor: "Calibri", major: "Calibri Light" },
    );
  const p = "<w:p><w:r><w:t>Hello</w:t></w:r></w:p>";

  test("a theme's body font and Normal's size mark each run", () => {
    const xml = tidyDocumentXml(
      p,
      styles(
        '<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/>',
        '<w:sz w:val="24"/>',
      ),
      readNumbering(""),
      new Map(),
      { minor: "Calibri", major: "Calibri Light" },
    );
    expect(xml).toContain("\uE006;12;Calibri\uE007Hello\uE008");
  });

  test("Arial 11pt, Letter's own, isn't marked", () => {
    const xml = tidyDocumentXml(
      p,
      styles('<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/>'),
      readNumbering(""),
    );
    expect(xml).not.toContain("\uE006");
  });
});

describe("table styles from styles.xml", () => {
  const styles = readTableStyles(`<w:styles ${W}>
    <w:style w:type="table" w:styleId="Base"><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="112233"/><w:insideH w:val="single" w:sz="4" w:color="112233"/></w:tblBorders></w:tblPr>
      <w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>
    <w:style w:type="table" w:styleId="Child"><w:basedOn w:val="Base"/>
      <w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:fill="ABCDEF"/></w:tcPr></w:tblStylePr></w:style>
  </w:styles>`);
  const row = (text: string) =>
    `<w:tr><w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr>`;
  const table = (style: string, look: string, body: string) =>
    `<w:tbl><w:tblPr><w:tblStyle w:val="${style}"/>${look}</w:tblPr>${body}</w:tbl>`;

  test("a style takes what it's based on, and tblLook turns parts on", () => {
    const out = styleTables(
      table("Child", "", row("Head") + row("Body")),
      styles,
    );
    const [head, body] = out.split("<w:tr>").slice(1);
    expect(head).toContain('w:fill="ABCDEF"');
    expect(head).toContain("<w:b/>");
    expect(head).toContain(
      '<w:top w:val="single" w:sz="4" w:space="0" w:color="112233"/>',
    );
    expect(body).not.toContain("<w:b/>");
    // Only the cells draw lines now
    expect(out).toContain('<w:insideH w:val="nil"/>');
    // The header row turned off (hex 0000)
    const off = styleTables(
      table("Child", '<w:tblLook w:val="0000"/>', row("Head")),
      styles,
    );
    expect(off).not.toContain("ABCDEF");
  });

  test("a table inside a cell gets its own style", () => {
    const nested = table("Child", "", row("Inner"));
    const out = styleTables(
      table(
        "Base",
        '<w:tblLook w:val="0000"/>',
        `<w:tr><w:tc><w:p/>${nested}</w:tc></w:tr>`,
      ),
      styles,
    );
    expect(out).toContain('w:fill="ABCDEF"');
    expect(out.indexOf("ABCDEF")).toBeGreaterThan(out.indexOf("Inner") - 400);
  });
});

describe("Word's spacing", () => {
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      `<body>${await docxToHtml(data)}</body>`,
      "text/html",
    );
  const load = async (url: URL) => open(await Bun.file(url).arrayBuffer());
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;
  const block = (d: Document, text: string, tags = "p, h1, h2, li") =>
    Array.from(d.querySelectorAll<HTMLElement>(tags)).find((el) =>
      el.textContent!.startsWith(text),
    )!;
  const cell = (d: Document, text: string) =>
    Array.from(d.querySelectorAll<HTMLElement>("td")).find((el) =>
      el.textContent!.trim().startsWith(text),
    )!;
  const resave = async (d: Document) =>
    open(
      bytes(
        await Packer.toBuffer(
          await htmlToDocx(d.body.innerHTML, "Again", EMPTY_HEADER_FOOTER),
        ),
      ),
    );

  test("lines are as tall as Word's: single and 1.15 in the font's own line", async () => {
    const clinic = await load(CLINIC);
    // Normal's 1.15 lines, in Calibri (whose single line is 1.22)
    const body = block(clinic, "Ms Sample was reviewed");
    expect(body.style.lineHeight).toBe("1.403");
    // The results table's style sets single lines
    expect(block(clinic, "HbA1c").style.lineHeight).toBe("1.22");
    // Calibri comes from the theme ("Calibri (Body)")
    const msa = await load(MSA);
    expect(block(msa, "MASTER SERVICES AGREEMENT").style.lineHeight).toBe(
      "1.22",
    );
    // 1.42 lines in Arial
    const offer = await load(OFFER);
    expect(block(offer, "Employment Offer Letter").style.lineHeight).toBe(
      "1.615",
    );
    // "At least 1pt" leaves single lines
    const statutes = await load(STATUTES);
    expect(block(statutes, "a) Participar").style.lineHeight).toBe("1.15");
  });

  test("headings keep Word's space above and below", async () => {
    const clinic = await load(CLINIC);
    const title = block(clinic, "Outpatient Clinic Report");
    expect(title.style.marginTop).toBe("24pt");
    expect(title.style.marginBottom).toBe("0pt");
    const results = block(clinic, "Results");
    expect(results.tagName).toBe("H2");
    expect(results.style.marginTop).toBe("10pt");
  });

  test("cells have Word's margins and rows its least height", async () => {
    // Word's default: 0.19 cm either side, nothing above or below
    const referral = await load(REFERRAL);
    const patient = cell(referral, "Patient");
    expect(patient.style.paddingTop).toBe("0pt");
    expect(patient.style.paddingLeft).toBe("5.4pt");
    // A Google Docs export sets its own
    const contractor = await load(FIXTURE);
    expect(cell(contractor, "Contractor").style.paddingTop).toBe("7.2pt");
    // Signature rows at least 0.4" tall
    const offer = await load(OFFER);
    expect(
      Array.from(offer.querySelectorAll<HTMLElement>("td")).some(
        (td) => td.style.height === "28.8pt",
      ),
    ).toBe(true);
  });

  test("spacing survives saving as Word", async () => {
    const clinic = await resave(await load(CLINIC));
    expect(block(clinic, "Ms Sample was reviewed").style.lineHeight).toBe(
      "1.403",
    );
    expect(block(clinic, "HbA1c").style.lineHeight).toBe("1.22");
    expect(block(clinic, "Outpatient Clinic Report").style.marginTop).toBe(
      "24pt",
    );
    expect(cell(clinic, "HbA1c").style.paddingLeft).toBe("5.4pt");
    const statutes = await resave(await load(STATUTES));
    expect(
      block(statutes, "a) Participar").style.getPropertyValue("--word-line"),
    ).toBe("23 atleast");
    const offer = await resave(await load(OFFER));
    expect(
      Array.from(offer.querySelectorAll<HTMLElement>("td")).some(
        (td) => td.style.height === "28.8pt",
      ),
    ).toBe(true);
  });
});

describe("Word's styles: bold, italic and capitals", () => {
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      `<body>${await docxToHtml(data)}</body>`,
      "text/html",
    );
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;
  // The styled run around a piece of text
  const run = (d: Document, text: string) =>
    Array.from(d.querySelectorAll<HTMLElement>("span")).find((s) =>
      s.textContent!.includes(text),
    )!;
  // The innermost element holding a piece of text
  const at = (d: Document, text: string) =>
    Array.from(d.body.querySelectorAll<HTMLElement>("*"))
      .filter((el) => el.textContent!.includes(text))
      .pop()!;
  let minutes: Document;
  let visa: Document;
  beforeAll(async () => {
    minutes = await open(await Bun.file(MINUTES).arrayBuffer());
    visa = await open(await Bun.file(VISA).arrayBuffer());
  });

  test("the board minutes keep the italic and capitals their styles set", () => {
    // Subtitle and Quote are italic in Word's template
    expect(run(minutes, "Minutes of the board").style.fontStyle).toBe("italic");
    expect(run(minutes, "That the accounts").style.fontStyle).toBe("italic");
    // Heading 4 is bold italic; Letter's headings are bold already
    const h4 = run(minutes, "Questions from the board");
    expect(h4.closest("h4")).not.toBeNull();
    expect(h4.style.fontStyle).toBe("italic");
    expect(h4.style.fontWeight).toBe("");
    // Intense Quote is bold italic body text
    const carried = run(minutes, "Carried:");
    expect(carried.style.fontWeight).toBe("700");
    expect(carried.style.fontStyle).toBe("italic");
    // House styles: "Attendees" in capitals, "Motion" bold small capitals
    expect(run(minutes, "Lindqvist").style.textTransform).toBe("uppercase");
    const motion = run(minutes, "Motion 2026/04");
    expect(motion.style.fontWeight).toBe("700");
    expect(motion.getAttribute("style")).toContain("small-caps");
  });

  test("a heading Word doesn't make bold isn't bold in Letter", async () => {
    // Heading 6 in Word's template: italic, not bold
    const h6 = run(minutes, "Safeguarding");
    expect(h6.style.fontStyle).toBe("italic");
    const xml = `<w:document ${W}><w:body>
      <w:p><w:pPr><w:pStyle w:val="Plain"/></w:pPr><w:r><w:t>Scope</w:t></w:r></w:p>
    </w:body></w:document>`;
    const styles = readStyles(`<w:styles ${W}>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
      <w:style w:type="paragraph" w:styleId="Plain"><w:name w:val="heading 2"/><w:rPr><w:sz w:val="32"/></w:rPr></w:style>
    </w:styles>`);
    const tidied = tidyDocumentXml(xml, styles, readNumbering(""));
    // n: not bold, against Letter's bold Heading 2
    expect(tidied).toContain("\uE006;;;n\uE007Scope");
  });

  test("the visa form's headings are black, as Word shows them", () => {
    // Its heading styles set no colour: Word's black, not Letter's grey
    const title = run(visa, "VISA APPLICATION FORM");
    expect(title.closest("h4")).not.toBeNull();
    expect(title.style.color).toBe("#202124");
  });

  test("the look survives saving as Word", async () => {
    const buffer = await Packer.toBuffer(
      await htmlToDocx(minutes.body.innerHTML, "Minutes", EMPTY_HEADER_FOOTER),
    );
    const again = await open(bytes(buffer));
    // Saved on the runs themselves, so they come back as <em> and <strong>
    const italic = (el: HTMLElement) =>
      el.style.fontStyle === "italic" || !!el.closest("em, i");
    const bold = (el: HTMLElement) =>
      el.style.fontWeight === "700" || !!el.closest("strong, b");
    expect(italic(at(again, "Minutes of the board"))).toBe(true);
    expect(italic(at(again, "That the accounts"))).toBe(true);
    expect(run(again, "Lindqvist").style.textTransform).toBe("uppercase");
    expect(run(again, "Motion 2026/04").getAttribute("style")).toContain(
      "small-caps",
    );
    expect(bold(at(again, "Carried:"))).toBe(true);
    expect(italic(at(again, "Carried:"))).toBe(true);
  });
});

describe("Word's paragraph indents", () => {
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      `<body>${await docxToHtml(data)}</body>`,
      "text/html",
    );
  const bytes = (buffer: Buffer) =>
    buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength,
    ) as ArrayBuffer;
  // The paragraph holding a piece of text
  const para = (d: Document, text: string) =>
    Array.from(d.querySelectorAll<HTMLElement>("p")).find((p) =>
      p.textContent!.includes(text),
    )!;
  const saved = async (d: Document) =>
    open(
      bytes(
        await Packer.toBuffer(
          await htmlToDocx(d.body.innerHTML, "Indents", EMPTY_HEADER_FOOTER),
        ),
      ),
    );

  test("the offer letter's clause text sits under its heading, half an inch in", async () => {
    const offer = await open(await Bun.file(OFFER).arrayBuffer());
    const clause = para(offer, "If Employee accepts this offer");
    expect(clause.style.marginLeft).toBe("36pt");
    expect(clause.style.textIndent).toBe("");
    const again = await saved(offer);
    expect(para(again, "If Employee accepts this offer").style.marginLeft).toBe(
      "36pt",
    );
  });

  test("the contractor agreement's clauses indent their first line", async () => {
    const doc = await open(await Bun.file(FIXTURE).arrayBuffer());
    const clause = para(doc, "Contractor will perform the Services");
    // w:firstLine="216": the number 0.15" in, the text wrapping to the margin
    expect(clause.style.textIndent).toBe("10.8pt");
    expect(clause.style.marginLeft).toBe("");
    const again = await saved(doc);
    expect(
      para(again, "Contractor will perform the Services").style.textIndent,
    ).toBe("10.8pt");
  });

  test("a style's indents count: Intense Quote is indented on both sides", async () => {
    const minutes = await open(await Bun.file(MINUTES).arrayBuffer());
    const quote = para(minutes, "Carried:");
    expect(quote.style.marginLeft).toBe("46.8pt");
    expect(quote.style.marginRight).toBe("46.8pt");
    // with the style's space above and below kept beside them
    expect(quote.style.marginTop).toBe("10pt");
    expect(quote.style.marginBottom).toBe("14pt");
    const again = await saved(minutes);
    expect(para(again, "Carried:").style.marginLeft).toBe("46.8pt");
    expect(para(again, "Carried:").style.marginRight).toBe("46.8pt");
  });

  test("the tax cases' title is indented as Word sets it", async () => {
    const tax = await open(await Bun.file(TAX).arrayBuffer());
    const title = para(tax, "ILLUSTRATIVE CASES");
    // w:left="1440" w:firstLine="720"
    expect(title.style.marginLeft).toBe("72pt");
    expect(title.style.textIndent).toBe("36pt");
  });

  test("a hanging indent stops at the margin, and saves as Word's hanging", async () => {
    const styles = readStyles(
      `<w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    );
    const xml = tidyDocumentXml(
      `<w:document ${W}><w:body><w:p><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:r><w:t>Term</w:t></w:r></w:p></w:body></w:document>`,
      styles,
      readNumbering(""),
    );
    expect(xml).toContain(";i36:0:-18;e10:10\uE003");
    const doc = new DOMParser().parseFromString(
      '<body><p style="margin-left: 36pt; text-indent: -18pt">Term</p></body>',
      "text/html",
    );
    const again = await saved(doc);
    expect(para(again, "Term").style.marginLeft).toBe("36pt");
    expect(para(again, "Term").style.textIndent).toBe("-18pt");
  });
});

describe("Word's header and footer distance", () => {
  const setup = async (url: URL) =>
    (await readDocxPageSetup(await Bun.file(url).arrayBuffer()))!;

  test("each file's own distance from the page edge, in cm", async () => {
    // 0.25" header and 0.3" footer on the offer letter and the contractor
    // agreement, 1 cm on the clinic report, 0.5" on the referral and MSA
    for (const [url, header, footer] of [
      [OFFER, 0.64, 0.76],
      [FIXTURE, 0.64, 0.76],
      [CLINIC, 1, 1.27],
      [REFERRAL, 1.27, 1.27],
      [MSA, 1.27, 0.76],
      // Word's default, which Letter uses for a file's header anyway
      [STATUTES, undefined, undefined],
    ] as const) {
      const page = await setup(url);
      expect(page.headerDistance).toBe(header);
      expect(page.footerDistance).toBe(footer);
    }
  });

  test("the page view puts the header and footer there", async () => {
    const style = pageStyle(await setup(OFFER));
    expect(style["--page-header"]).toBe("24px");
    expect(style["--page-footer"]).toBe("29px");
    // Letter's own documents keep theirs in the middle of the margin
    expect(
      pageStyle({
        size: "a4",
        orientation: "portrait",
        margins: { top: 2.5, bottom: 2.5, left: 2.5, right: 2.5 },
      })["--page-header"],
    ).toBeUndefined();
  });

  test("saving as Word keeps them", async () => {
    const page = await setup(MSA);
    const saved = await Packer.toBuffer(
      await htmlToDocx("<p>Terms</p>", "MSA", EMPTY_HEADER_FOOTER, page),
    );
    const again = await readDocxPageSetup(saved.buffer as ArrayBuffer);
    expect(again?.headerDistance).toBe(1.27);
    expect(again?.footerDistance).toBe(0.76);
    expect(again?.margins).toEqual(page.margins);
  });
});

describe("Word's list indents", () => {
  const open = async (url: URL) =>
    new DOMParser().parseFromString(
      sanitizeHtml(await docxToHtml(await Bun.file(url).arrayBuffer())),
      "text/html",
    );
  const lists = (doc: Document) =>
    Array.from(doc.querySelectorAll<HTMLElement>("ol"));

  test("the MSA's clause numbers sit at 0.5\" and wrap to the margin", async () => {
    const [clauses, definitions] = lists(await open(MSA));
    // "1." at the margin, its lines from the margin too
    expect(clauses!.style.paddingLeft).toBe("0pt");
    expect(clauses!.style.textIndent).toBe("0pt");
    expect(clauses!.style.getPropertyValue("list-style-position")).toBe(
      "inside",
    );
    // "1.1" half an inch in, its lines back at the margin
    expect(definitions!.getAttribute("data-style")).toBe("outline");
    expect(definitions!.style.paddingLeft).toBe("0pt");
    expect(definitions!.style.textIndent).toBe("36pt");
    expect(definitions!.style.getPropertyValue("list-style-position")).toBe(
      "inside",
    );
  });

  test("a hanging list keeps Word's text position", async () => {
    // "How to set up an agreement": text at 0.5", number hanging 0.25"
    const steps = lists(await open(FIXTURE))[0]!;
    expect(steps.style.paddingLeft).toBe("36pt");
    expect(steps.style.getPropertyValue("--word-hanging")).toBe("18pt");
    expect(steps.style.getPropertyValue("list-style-position")).toBe("");
  });

  test("saving as Word writes the indents into the numbering", async () => {
    const doc = await open(MSA);
    const saved = await Packer.toBuffer(
      await htmlToDocx(doc.body.innerHTML, "MSA", EMPTY_HEADER_FOOTER),
    );
    const { default: JSZip } = await import("jszip");
    const zip = await JSZip.loadAsync(saved);
    const numbering = await zip.file("word/numbering.xml")!.async("string");
    expect(numbering).toMatch(/<w:ind w:left="0" w:firstLine="720"\/>/);
    expect(numbering).toMatch(/<w:ind w:left="0" w:firstLine="0"\/>/);
    // And open the same again
    const again = new DOMParser().parseFromString(
      sanitizeHtml(await docxToHtml(saved.buffer as ArrayBuffer)),
      "text/html",
    );
    const reopened = lists(again)[1]!;
    expect(reopened.style.textIndent).toBe("36pt");
    expect(reopened.style.paddingLeft).toBe("0pt");
  });

  test("Letter's own lists keep Letter's indent", () => {
    const doc = new DOMParser().parseFromString(
      "<ol><li>One</li></ol>",
      "text/html",
    );
    expect(listWordIndent(doc.querySelector("ol")!)).toBeUndefined();
  });
});

describe("Word's tab stops", () => {
  test("a footer's page number on a right tab stop goes right", async () => {
    // "OpenAgreements … CC BY 4.0 <tab> Page X of Y", the stop at 7"
    const hf = (await readDocxHeaderFooter(
      await Bun.file(OFFER).arrayBuffer(),
    ))!;
    expect(hf.pageNumbers).toBe("footer");
    expect(hf.pageNumberAlign).toBe("right");
    expect(hf.pageNumberFormat).toBe("pageOfTotal");
    expect(hf.footer).toContain("Free to use under CC BY 4.0");
    // Saving as Word and opening again keeps it on the right
    const saved = await Packer.toBuffer(
      await htmlToDocx("<p>Offer</p>", "Offer", hf),
    );
    const again = await readDocxHeaderFooter(saved.buffer as ArrayBuffer);
    expect(again?.pageNumberAlign).toBe("right");
  });

  test("tabs follow the stops the paragraph and its style set", () => {
    const band = (tabs: string) =>
      `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:pStyle w:val="Footer"/>${tabs}</w:pPr><w:r><w:t>Terms</w:t></w:r><w:r><w:tab/></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:hdr>`;
    const styles = readStyleTabs(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Footer"><w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr></w:style></w:styles>`,
    );
    expect(styles.get("Footer")).toEqual([
      { kind: "center", pos: 4680 },
      { kind: "right", pos: 9360 },
    ]);
    // The style's first stop is its centre one
    expect(readBand(band(""), styles).pageNumber?.align).toBe("center");
    // The paragraph clears it: the tab goes to the right stop
    expect(
      readBand(
        band(`<w:tabs><w:tab w:val="clear" w:pos="4680"/></w:tabs>`),
        styles,
      ).pageNumber?.align,
    ).toBe("right");
    // With no stops anywhere, Letter's slots in turn
    expect(readBand(band("")).pageNumber?.align).toBe("center");
  });

  test('a clause number is followed by a tab to the next 0.5" stop', async () => {
    const css = await Bun.file(
      new URL("../DocumentEditor.css", import.meta.url),
    ).text();
    expect(css).toMatch(
      /ol\[style\*="list-style-position: inside"\] \{\s*tab-size: 36pt;/,
    );
    expect(css).toContain('content: counters(list-item, ".") "\\9";');
  });
});

describe("Word list numbers' own look", () => {
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      sanitizeHtml(await docxToHtml(data)),
      "text/html",
    );
  const lists = (doc: Document) =>
    Array.from(doc.querySelectorAll<HTMLElement>("ol"));
  const prop = (list: HTMLElement, name: string) =>
    list.style.getPropertyValue(name).trim();

  test("the MSA's clause numbers are bold, as its numbering level sets", async () => {
    const [clauses, definitions] = lists(
      await open(await Bun.file(MSA).arrayBuffer()),
    );
    // "1." bold small capitals, "1.1" bold, both 11pt Calibri
    expect(prop(clauses!, "--number-weight")).toBe("bold");
    expect(prop(clauses!, "--number-caps")).toBe("small-caps");
    expect(prop(definitions!, "--number-weight")).toBe("bold");
    expect(prop(definitions!, "--number-caps")).toBe("normal");
    expect(prop(definitions!, "--number-size")).toBe("11pt");
    expect(prop(definitions!, "--number-font")).toMatch(/^Calibri/);
  });

  test("the contractor agreement's clause numbers are 8pt Arial", async () => {
    const terms = lists(await open(await Bun.file(FIXTURE).arrayBuffer())).find(
      (ol) => prop(ol, "--number-size") === "8pt",
    );
    expect(terms).toBeDefined();
    expect(prop(terms!, "--number-font")).toMatch(/^Arial/);
    expect(prop(terms!, "--number-weight")).toBe("normal");
  });

  test("the numbers' look saves into Word's numbering and opens again", async () => {
    const doc = await open(await Bun.file(MSA).arrayBuffer());
    const saved = await Packer.toBuffer(
      await htmlToDocx(doc.body.innerHTML, "MSA", EMPTY_HEADER_FOOTER),
    );
    const { default: JSZip } = await import("jszip");
    const zip = await JSZip.loadAsync(saved);
    const numbering = await zip.file("word/numbering.xml")!.async("string");
    const level =
      /<w:lvl w:ilvl="0"[^>]*>(?:(?!<\/w:lvl>)[\s\S])*?<w:lvlText w:val="%1\."\/>[\s\S]*?<\/w:lvl>/.exec(
        numbering,
      )![0];
    expect(level).toContain("<w:b/>");
    expect(level).toContain("<w:smallCaps/>");
    expect(level).toContain('<w:sz w:val="22"/>');
    const [clauses, definitions] = lists(
      await open(saved.buffer as ArrayBuffer),
    );
    expect(prop(clauses!, "--number-weight")).toBe("bold");
    expect(prop(clauses!, "--number-caps")).toBe("small-caps");
    expect(prop(definitions!, "--number-weight")).toBe("bold");
  }, 30_000);

  test("a number with no look of its own looks like its item", async () => {
    const css = await Bun.file(
      new URL("../DocumentEditor.css", import.meta.url),
    ).text();
    // each list resets the look, so a list inside one doesn't take it
    expect(css).toMatch(
      /\.wysiwyg-editor ol,\s*\.wysiwyg-editor ul \{\s*--number-weight: initial;/,
    );
    expect(css).toContain("font-weight: var(--number-weight);");
  });
});

describe("Word's default font", () => {
  const setup = async (url: URL) =>
    readDocxPageSetup(await Bun.file(url).arrayBuffer());

  test("each file's body font comes from its Normal style or defaults", async () => {
    // Normal in Times New Roman, under the theme's Calibri defaults
    expect((await setup(MSA))?.font).toBe("Times New Roman");
    // The theme's body font (minorHAnsi)
    expect((await setup(MINUTES))?.font).toBe("Cambria");
    expect((await setup(SUMMARY))?.font).toBe("Calibri");
    expect((await setup(TAX))?.font).toBe("Perpetua");
    // No styles part: Word's own Calibri, not Letter's Arial
    expect((await setup(INVOICE))?.font).toBe("Calibri");
    // A Google Docs export in Arial keeps Letter's own
    expect((await setup(FIXTURE))?.font).toBeUndefined();
  });

  test("the Normal style wins over the document defaults", () => {
    const styles = (normal: string) => `<w:styles ${W}>
      <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr></w:rPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>${normal}</w:style>
    </w:styles>`;
    expect(wordBodyFont(styles(""))).toBe("Georgia");
    expect(
      wordBodyFont(
        styles(
          '<w:rPr><w:rFonts w:ascii="Garamond" w:hAnsi="Garamond"/></w:rPr>',
        ),
      ),
    ).toBe("Garamond");
    expect(wordBodyFont(undefined)).toBe("Calibri");
    expect(wordBodyFont(`<w:styles ${W}/>`)).toBeUndefined();
  });

  test("the page shows it, falling back to a font of the same widths", async () => {
    const style = pageStyle((await setup(INVOICE))!);
    expect(style["--page-font"]).toBe("Calibri, Arial, sans-serif");
    // Perpetua is rarely installed: Times New Roman's widths stand in
    expect(pageStyle((await setup(TAX))!)["--page-font"]).toBe(
      'Perpetua, "Times New Roman", serif',
    );
    const css = await Bun.file(
      new URL("../DocumentEditor.css", import.meta.url),
    ).text();
    expect(css).toContain(
      "font-family: var(--page-font, Arial, Helvetica, sans-serif);",
    );
  });

  test("it saves as Word's default font and opens again", async () => {
    const page = (await setup(MINUTES))!;
    const saved = await Packer.toBuffer(
      await htmlToDocx("<p>Minutes</p>", "Minutes", EMPTY_HEADER_FOOTER, page),
    );
    const { default: JSZip } = await import("jszip");
    const zip = await JSZip.loadAsync(saved);
    const styles = await zip.file("word/styles.xml")!.async("string");
    expect(styles).toMatch(
      /<w:rPrDefault><w:rPr><w:rFonts w:ascii="Cambria"[^>]*\/>/,
    );
    const again = await readDocxPageSetup(saved.buffer as ArrayBuffer);
    expect(again?.font).toBe("Cambria");
    // and a document in Letter's own font saves none of its own
    const plain = await Packer.toBuffer(
      await htmlToDocx("<p>Notes</p>", "Notes", EMPTY_HEADER_FOOTER),
    );
    expect(
      (await readDocxPageSetup(plain.buffer as ArrayBuffer))?.font,
    ).toBeUndefined();
  });
});

describe("printing Word's headers and footers as laid out", () => {
  const bands = async (url: URL) =>
    (await readDocxHeaderFooter(await Bun.file(url).arrayBuffer()))!;
  const html = async (url: URL) =>
    sanitizeHtml(await docxToHtml(await Bun.file(url).arrayBuffer()));
  const sheetsOf = (markup: string) =>
    Array.from(
      new DOMParser()
        .parseFromString(`<body>${markup}</body>`, "text/html")
        .querySelectorAll<HTMLTableElement>("table.print-sheet"),
    );

  test("the clinic report prints its letterhead, its footer counts pages", async () => {
    const hf = await bands(CLINIC);
    // The footer has "Page X of Y": only the page margins can count pages
    expect(printedBands(hf)).toEqual({ header: true, footer: false });
    const [sheet, ...rest] = sheetsOf(
      printSheets(await html(CLINIC), hf, document)!,
    );
    expect(rest).toHaveLength(0);
    const head = sheet!.tHead!;
    expect(head.querySelector("img")).not.toBeNull();
    expect(head.textContent).toContain("Northgate Hospital");
    expect(sheet!.tFoot).toBeNull();
    expect(sheet!.tBodies[0]!.textContent).toContain(
      "Outpatient Clinic Report",
    );
    // The header isn't also printed as a line of text in the margin
    const css = printCss(hf);
    expect(css).not.toContain("@top-");
    expect(css).toContain("@bottom-right");
  });

  test("the offer letter prints each section with its own header", async () => {
    const hf = await bands(OFFER);
    expect(printedBands(hf).header).toBe(true);
    const sheets = sheetsOf(printSheets(await html(OFFER), hf, document)!);
    expect(
      sheets.map((s) => s.tHead!.textContent!.trim().toLowerCase()),
    ).toEqual([
      "cover terms (california)",
      "standard terms (california)",
      "signature page (california)",
    ]);
    expect(sheets[0]!.tBodies[0]!.textContent).toContain(
      "Employment Offer Letter",
    );
    expect(sheets[2]!.getAttribute("data-section")).toBe("2");
    // each section's sheet prints on its section's named page
    expect(printCss(hf)).toContain(
      '.print-sheet[data-section="2"] { page: letter-section-2; }',
    );
  });

  test("the page margin is Word's header distance, the band takes the rest", () => {
    const css = sheetsPageCss(
      {
        size: "a4",
        orientation: "portrait",
        margins: { top: 3, bottom: 2.54, left: 2.2, right: 2.2 },
        headerDistance: 1,
      },
      { header: true, footer: false },
    );
    expect(css).toContain("@page { margin-top: 1cm; }");
    expect(css).toContain(".print-header { min-height: 2cm; }");
    expect(
      sheetsPageCss(
        {
          size: "a4",
          orientation: "portrait",
          margins: { top: 2.5, bottom: 2.5, left: 2.5, right: 2.5 },
        },
        { header: false, footer: false },
      ),
    ).toBe("");
  });

  test("a different first page, or Letter's own line, prints in the margins", async () => {
    const hf = await bands(CLINIC);
    expect(printedBands({ ...hf, differentFirstPage: true })).toEqual({
      header: false,
      footer: false,
    });
    expect(
      printSheets(
        "<p>Hi</p>",
        { ...EMPTY_HEADER_FOOTER, header: "Acme" },
        document,
      ),
    ).toBeUndefined();
  });
});

describe("Word tables' own width and place", () => {
  const open = async (data: ArrayBuffer) =>
    new DOMParser().parseFromString(
      sanitizeHtml(await docxToHtml(data)),
      "text/html",
    );
  const W_DOC = (tblPr: string) =>
    `<w:document ${W}><w:body><w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl></w:body></w:document>`;

  test("width, alignment and indent are read from each table", () => {
    expect(
      tablePlacements(
        W_DOC('<w:tblW w:w="8100" w:type="dxa"/><w:jc w:val="center"/>'),
      ),
    ).toEqual([{ width: 8100, align: "center" }]);
    expect(
      tablePlacements(
        W_DOC(
          '<w:tblW w:w="2500" w:type="pct"/><w:tblInd w:w="360" w:type="dxa"/>',
        ),
      ),
    ).toEqual([{ percent: 50, indent: 360 }]);
    // Full width and auto widths are Letter's own
    expect(tablePlacements(W_DOC('<w:tblW w:w="5000" w:type="pct"/>'))).toEqual(
      [{}],
    );
    expect(tablePlacements(W_DOC('<w:tblW w:w="0" w:type="auto"/>'))).toEqual([
      {},
    ]);
  });

  test("the tax cases' tables are 5.6\" wide and centred, as in Word", async () => {
    const doc = await open(await Bun.file(TAX).arrayBuffer());
    const tables = Array.from(
      doc.querySelectorAll<HTMLElement>("body > table"),
    );
    expect(tables.length).toBeGreaterThan(0);
    expect(tables[0]!.style.width).toBe("405pt");
    for (const table of tables) {
      // 5.5" to 5.6", narrower than the text
      expect(parseFloat(table.style.width)).toBeGreaterThan(390);
      expect(parseFloat(table.style.width)).toBeLessThan(410);
      expect(table.style.marginLeft).toBe("auto");
      expect(table.style.marginRight).toBe("auto");
    }
  });

  test("they save back to Word the same", async () => {
    const doc = await open(await Bun.file(TAX).arrayBuffer());
    const saved = await Packer.toBuffer(
      await htmlToDocx(doc.body.innerHTML, "Tax", EMPTY_HEADER_FOOTER),
    );
    const { default: JSZip } = await import("jszip");
    const zip = await JSZip.loadAsync(saved);
    const xml = await zip.file("word/document.xml")!.async("string");
    const placed = tablePlacements(xml);
    expect(placed.length).toBeGreaterThan(0);
    expect(placed[0]).toEqual({ width: 8100, align: "center" });
    // and the columns keep their shares of the table, not of the page
    const grid = tableColumnWidths(xml)[0]!;
    const again = await open(saved.buffer as ArrayBuffer);
    expect(again.querySelector<HTMLElement>("table")!.style.width).toBe(
      "405pt",
    );
    expect(grid.reduce((a, b) => a + b, 0)).toBeCloseTo(100, 0);
  });

  test("an indented table keeps its indent; Letter's own tables fill the width", async () => {
    const indented = new DOMParser().parseFromString(
      '<table style="margin-left: 18pt; width: 300pt"><tr><td>A</td></tr></table>',
      "text/html",
    );
    const saved = await Packer.toBuffer(
      await htmlToDocx(indented.body.innerHTML, "T", EMPTY_HEADER_FOOTER),
    );
    const { default: JSZip } = await import("jszip");
    const xml = await (
      await JSZip.loadAsync(saved)
    )
      .file("word/document.xml")!
      .async("string");
    expect(tablePlacements(xml)[0]).toEqual({ width: 6000, indent: 360 });
    const plain = await Packer.toBuffer(
      await htmlToDocx(
        "<table><tr><td>A</td></tr></table>",
        "T",
        EMPTY_HEADER_FOOTER,
      ),
    );
    const plainXml = await (
      await JSZip.loadAsync(plain)
    )
      .file("word/document.xml")!
      .async("string");
    expect(tablePlacements(plainXml)[0]).toEqual({});
  });
});

describe("Word footers with page numbers, printed as laid out", () => {
  const bands = async (url: URL) =>
    (await readDocxHeaderFooter(await Bun.file(url).arrayBuffer()))!;
  /** One @page rule's margin boxes, by name. */
  const boxesOf = (css: string, page = "@page {") => {
    const start = css.indexOf(page);
    const end = css.indexOf("\n}\n", start);
    const rule = css.slice(start, end);
    return Object.fromEntries(
      Array.from(rule.matchAll(/@([a-z-]+) \{ (.*) \}/g), (m) => [m[1], m[2]]),
    );
  };

  test("the clinic report's footer prints both lines in its own font", async () => {
    const hf = await bands(CLINIC);
    const boxes = boxesOf(printCss(hf, { footer: 1.25 }));
    // Line 1 on the left, line 2 ("Page X of Y") on the right, under it
    expect(boxes["bottom-left"]).toContain(
      'content: "Confidential: patient information" "\\A" "\\00a0";',
    );
    expect(boxes["bottom-right"]).toContain(
      'content: "\\00a0" "\\A" "Page " counter(page) " of " counter(pages);',
    );
    for (const box of [boxes["bottom-left"], boxes["bottom-right"]]) {
      expect(box).toContain("font-family: Calibri, sans-serif");
      expect(box).toContain("font-size: 8.5pt");
      expect(box).toContain("padding-bottom: 1.25cm");
      expect(box).not.toContain("#5f6368");
    }
  });

  test("the statutes' page number sits beside the title, as Word's frame does", async () => {
    const hf = await bands(STATUTES);
    expect(hf.footerHtml).toContain('class="hf-frame-right"');
    const css = printCss(hf);
    const boxes = boxesOf(css);
    expect(boxes["bottom-center"]).toContain(
      'content: "Estatutos do Conselho Nacional da Indústria do Golfe";',
    );
    // Same line: no line break before the number
    expect(boxes["bottom-right"]).toContain("content: counter(page);");
    // Nothing on page 1, as in Word
    expect(boxesOf(css, "@page :first {")).toEqual({
      "bottom-center": "content: none;",
      "bottom-right": "content: none;",
    });
  });

  test("the statutes' frame saves back to Word", async () => {
    const hf = await bands(STATUTES);
    const saved = await Packer.toBuffer(
      await htmlToDocx("<p>Artigo</p>", "Statutes", hf),
    );
    const { default: JSZip } = await import("jszip");
    const zip = await JSZip.loadAsync(saved);
    const footers = await Promise.all(
      Object.keys(zip.files)
        .filter((f) => /^word\/footer\d*\.xml$/.test(f))
        .map((f) => zip.file(f)!.async("string")),
    );
    expect(footers.join("")).toMatch(
      /<w:framePr [^>]*w:xAlign="right"[^>]*w:wrap="around"/,
    );
    const again = await readDocxHeaderFooter(saved.buffer as ArrayBuffer);
    expect(again?.footerHtml).toContain('class="hf-frame-right"');
  });

  test("the referral letter prints its first page's own page number", async () => {
    const hf = await bands(REFERRAL);
    expect(hf.differentFirstPage).toBe(true);
    const first = boxesOf(printCss(hf), "@page :first {");
    expect(first["bottom-center"]).toContain('content: "Page " counter(page);');
    expect(first["bottom-center"]).toContain("font-family: Calibri");
    // The later pages' header isn't on page 1
    expect(first["top-left"]).toBe("content: none;");
  });

  test("a band with a picture keeps Letter's line in the margins", () => {
    const css = printCss({
      ...EMPTY_HEADER_FOOTER,
      footer: "Acme",
      pageNumbers: "footer",
      footerHtml:
        '<p><img src="data:image/png;base64,AA=="></p><p>Acme <span class="hf-page">1</span></p>',
    });
    expect(css).toContain('@bottom-left { content: "Acme"; font-family: Arial');
  });
});

describe("Word's one-line headers and footers in their own font", () => {
  const bands = async (url: URL) =>
    (await readDocxHeaderFooter(await Bun.file(url).arrayBuffer()))!;

  test("each band keeps the font, size and colour Word gives it", async () => {
    const offer = await bands(OFFER);
    expect(offer.footerLook).toEqual({ size: 9, color: "494A4B" });
    expect(offer.sections?.[0]?.footerLook).toEqual(offer.footerLook);
    const contractor = await bands(FIXTURE);
    expect(contractor.headerLook).toEqual({
      size: 9,
      color: "107087",
      bold: true,
    });
    expect(contractor.footerLook).toEqual({ size: 6.5 });
    expect((await bands(REFERRAL)).footerLook).toEqual({ font: "Calibri" });
    expect((await bands(MSA)).footerLook).toEqual({
      font: "Times New Roman",
      size: 8,
    });
    // Bands Word laid out keep their HTML instead
    expect((await bands(CLINIC)).footerLook).toBeUndefined();
  });

  test("they print in that font at Word's distance, not Letter's grey Arial", async () => {
    const css = printCss(await bands(FIXTURE), { header: 1.27, footer: 1.27 });
    expect(css).toContain(
      '@top-right { content: "SOW"; font-family: Arial, sans-serif; font-size: 9pt; color: #107087; font-weight: bold; vertical-align: top; padding-top: 1.27cm;',
    );
    expect(css).toMatch(
      /@bottom-left \{ content: "Common Paper[^"]*"; font-family: Arial, sans-serif; font-size: 6.5pt; color: #000000;/,
    );
    expect(css).not.toContain("#5f6368");
    // The body font stands in for a band without a font of its own
    expect(printCss(await bands(OFFER), { font: "Calibri" })).toContain(
      '"Page " counter(page) " of " counter(pages); font-family: Calibri, sans-serif; font-size: 9pt; color: #494A4B;',
    );
  });

  test("they save back to Word with that font", async () => {
    const hf = await bands(FIXTURE);
    const saved = await Packer.toBuffer(
      await htmlToDocx("<p>SOW</p>", "SOW", hf),
    );
    const again = await readDocxHeaderFooter(saved.buffer as ArrayBuffer);
    expect(again?.headerLook).toEqual(hf.headerLook);
    expect(again?.footerLook).toEqual(hf.footerLook);
    expect(again?.header).toBe("SOW");
  });

  test("Letter's own band stays Letter's", async () => {
    const hf = {
      ...EMPTY_HEADER_FOOTER,
      header: "Acme Ltd",
      pageNumbers: "footer" as const,
    };
    const saved = await Packer.toBuffer(
      await htmlToDocx("<p>Hi</p>", "Hi", hf),
    );
    const again = await readDocxHeaderFooter(saved.buffer as ArrayBuffer);
    expect(again?.headerLook).toBeUndefined();
    expect(again?.footerLook).toBeUndefined();
    expect(printCss(again)).toContain("color: #5f6368");
  });
});

test("a band look from a file can't write its own CSS", () => {
  const css = printCss({
    ...EMPTY_HEADER_FOOTER,
    header: "Acme",
    headerLook: {
      font: 'X"; } body { display: none',
      color: "red; x: y",
      size: 9,
    },
  });
  expect(css).not.toContain("display: none");
  expect(css).toContain("font-size: 9pt; color: #000000;");
});

describe("Word's page length", () => {
  const html = async (url: URL) =>
    sanitizeHtml(await docxToHtml(await Bun.file(url).arrayBuffer()));
  const dom = async (url: URL) =>
    new DOMParser().parseFromString(
      `<body>${await html(url)}</body>`,
      "text/html",
    ).body;

  test("a Word table has no space under it", async () => {
    const referral = await dom(REFERRAL);
    const tables = Array.from(referral.querySelectorAll(":scope > table"));
    expect(tables.length).toBe(2);
    for (const table of tables)
      expect((table as HTMLElement).style.marginBottom).toBe("0pt");
  });

  test("a list style's items have no space between them, the last its own after", async () => {
    const list = (await dom(REFERRAL)).querySelector("ul") as HTMLElement;
    const items = Array.from(list.children) as HTMLElement[];
    expect(items).toHaveLength(3);
    for (const item of items) expect(item.style.marginBottom).toBe("0pt");
    expect(list.style.marginBottom).toBe("10pt");
  });

  test("a heading's line is measured in its own size, not Letter's", async () => {
    const heading = Array.from(
      (await dom(REFERRAL)).querySelectorAll("h2"),
    ).find((h) => h.textContent === "Recent results") as HTMLElement;
    expect(heading.style.fontSize).toBe("13pt");
  });

  test("a blank line is as tall as its paragraph mark's size", async () => {
    const body = await dom(TAX);
    const blocks = Array.from(body.children) as HTMLElement[];
    const note = blocks.findIndex((b) =>
      b.textContent?.startsWith(
        "** With maximum transferability between spouses of €43",
      ),
    );
    const blanks = blocks.slice(note + 1, note + 7);
    expect(blanks.every((b) => !b.textContent?.trim())).toBe(true);
    for (const blank of blanks) expect(blank.style.fontSize).toBe("8pt");
    // and text all in Times New Roman is measured in it
    expect(blocks[note]!.style.fontFamily).toContain("Times New Roman");
  });

  test("a paragraph mark bigger than its text only lifts the last line", async () => {
    // The contractor agreement's signature fields: 8pt text, a 9pt mark
    const clause = Array.from((await dom(FIXTURE)).querySelectorAll("p")).find(
      (p) => p.getAttribute("style")?.includes("--mark-size"),
    ) as HTMLElement;
    expect(clause).toBeDefined();
    expect(clause.textContent).toMatch(/^\{\w+\}$/);
    expect(clause.style.getPropertyValue("--mark-size")).toBe("9pt");
    expect(clause.style.fontSize).toBe("8pt");
  });

  test("printing doesn't take the small-screen layout", async () => {
    // A printed A4 page is narrower than 840px, so small-screen rules hit print
    for (const css of ["../HeaderFooter.css", "../DocumentEditor.css"]) {
      const text = await Bun.file(new URL(css, import.meta.url)).text();
      expect(text).not.toMatch(/@media \(max-width: 840px\)/);
    }
  });
});
