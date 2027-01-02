# Real-world file compatibility fixtures

Files that Cells and Letter must open like Excel and Word do. Each one
reproduces what a real file we tested does, and comes with the tests that
load it (`apps/cells/__tests__/xlsxCompat.test.ts` and similar).

## loan-schedule.xlsx

Shaped like Excel's own **Loan Amortization Schedule** template, which an
accountant or anyone with a loan is likely to have. The real file we tested
was downloaded on 2026-11-26 from a public GitHub repository:

https://media.githubusercontent.com/media/Cqkkkkkk/TableCrawler/HEAD/storage/invoce/loan_amortization_schedule.xlsx

That file is Microsoft's template, and that repository has no licence, so it
isn't copied here. `make_loan_schedule.py` builds a file with the same
sheet, table, names, formulas and formats, and writes the package the way
Excel's templates do. Run it with `python3 test/fixtures/compat/make_loan_schedule.py`
(it needs openpyxl).

What it covers:

- `docProps/app.xml` written with an `ap:` namespace prefix, and
  relationships with absolute targets (`/xl/tables/table1.xml`). Before the
  fix, the file wouldn't open in Cells at all.
- A table (`PaymentSchedule3`) whose formulas use structured references:
  `PaymentSchedule3[[#This Row],[Interest]]`, `[[#Headers],[…]]`,
  `PaymentSchedule3[Ending↵Balance]`.
- Defined names that are formulas, not ranges (`LoanIsGood`,
  `TotalInterest`, `ActualNumberOfPayments`), some used with the sheet name
  (`'Loan Schedule'!LoanIsGood`).
- A running total `SUM(INDEX(Table[Interest],1,1):[@Interest])`.
- Number formats `"$"#,##0.00` and `0.00%`.

## bank-rate-sheet.xlsx

A bank's daily rate sheet: market rates and advance rates on ten sheets,
"Indications as of 01/31/2014 at 08:38 AM". An accountant or treasurer
downloads one like it from their bank. It's Apache POI's test file
`56278.xlsx`, attached to POI bug 56278 by the person who had the file, and
copied unchanged from:

https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/56278.xlsx

Licence: Apache License 2.0, as for the rest of Apache POI
(https://www.apache.org/licenses/LICENSE-2.0). It holds published market
rates, no one's personal details. Cells tests it with
`apps/cells/__tests__/xlsxCompat.test.ts`. What it covers:

- Rows and cells written without their `r="…"` address, and no
  `styles.xml`, the way exports from business systems write them. Excel
  opens the file; before the fix Cells refused it ("Invalid row number in
  model").
- Long text in A2 that Excel lets run on over the empty cells to its right.
  Before the fix Cells cut it off at the column edge.

## conditional-formatting-samples.xlsx

A sales and products workbook of 18 sheets, each showing one kind of
conditional formatting: highlighted values, colour scales over category
sales, data bars comparing mountain heights, icon sets on regional sales,
banded rows. It's Excel's own sample workbook for conditional formatting,
the kind an office worker or accountant gets handed as a starting point.
It's Apache POI's test file `ConditionalFormattingSamples.xlsx`, copied
unchanged from:

https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/ConditionalFormattingSamples.xlsx

Licence: Apache License 2.0, as for the rest of Apache POI
(https://www.apache.org/licenses/LICENSE-2.0). Its customers, products and
sales figures are made-up sample data, no one's personal details. Cells
tests it with `apps/cells/__tests__/xlsxCompat.test.ts`. What it covers:

- An auto filter with an icon filter (`<iconFilter>`), which ExcelJS can't
  read. Before the fix Cells refused the file ("Unexpected xml node in
  parseOpen: iconFilter").
- Columns styled all the way out to XFD (`<col min="10" max="16384">`), as
  templates often are. Before the fix Cells kept a width for each of the
  16,384 columns, and saving the workbook on this device froze the page.
- Data bars (sheet "Mountains"), with their empty and full points at the
  lowest and highest numbers, at percents, at percentiles and at a number.
  Before the fix Cells dropped them.
- The double box round the top seller on "Products2" (F2 and F5), which
  showed as a thin one. It now draws as two lines and saves back as double.

## independent-contractor-agreement.docx

Common Paper's **Independent Contractor Agreement** (version 1.0), a
standard contract a lawyer or a small company's admin is likely to have
open. Copied unchanged from the `open-agreements` npm package (0.10.2,
`templates/common-paper-cc-by-4.0/common-paper-independent-contractor-agreement/template.docx`),
downloaded on 2026-11-27. The fields are still `{placeholders}`, so it holds
no one's details.

Source: https://commonpaper.com/standards/independent-contractor-agreement.
Licence: CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/). Based on
the Common Paper Independent Contractor Agreement, available at
https://commonpaper.com. Copyright Common Paper, Inc.

The file is a Google Docs export, and Letter tests it with
`apps/letter/__tests__/docxCompat.test.ts`. What it covers:

- Clauses numbered 1. / 1.1 / a. by a multilevel list on the Heading 1
  style. Before the fix every number was lost.
- Clauses written in Heading 1 but formatted as body text (8 pt, not bold).
  Before the fix each one showed as a large bold heading.
- Every table row marked `<w:tblHeader w:val="0"/>`. Before the fix every
  cell of every table was bold, as a header.
- Yellow highlighted fields to fill in, which came in unhighlighted.
- Each clause's first line indented 0.15" (w:firstLine), with the text
  wrapping back to the margin, as in Word. Before the fix the indent was
  lost. It survives saving as Word.
- The header and footer distance (0.25" and 0.3"), as in the offer
  letter: Letter puts them there and saves them back.
- The numbered steps under "How to set up an agreement" keep Word's list
  indent: text at 0.5", the number hanging 0.25" before it, where Letter
  used its own 36px. Saving as Word keeps it.
- Its two sections: the statement of work, headed "SOW", and the terms,
  headed "TERMS AND CONDITIONS", which has no footer of its own and keeps
  the first section's, as in Word. Before the fix Letter showed "TERMS AND
  CONDITIONS" from page 1. It now starts the terms on a new page with their
  own header, on screen, in print and when saved as Word. Not yet: the
  terms restart their page numbers at 1.
- The headers and footers in their own font: "SOW" in bold 9pt teal and
  the licence line in 6.5pt, on screen, in print and saved back to Word.
  Before the fix both showed in Letter's grey 9pt Arial.
- The terms' clause numbers in 8pt Arial, as their numbering level sets,
  next to 8pt text. Before the fix they took the list's default size. They
  save back to Word the same way.

## employment-offer-letter.docx

OpenAgreements' **Employment Offer Letter (California)** (version 0.1.0),
the letter an office manager or HR admin sends a new hire. Copied unchanged
from the `open-agreements` npm package (0.10.2,
`templates/openagreements-cc-by-4.0/openagreements-employment-offer-letter-california/template.docx`),
downloaded on 2026-11-29. Its fields are still `[placeholders]`, so it holds
no one's details.

Source: https://github.com/open-agreements/open-agreements/tree/main/templates/openagreements-employment-offer-letter-california.
Licence: CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/). Authored
by OpenAgreements contributors.

Letter tests it with `apps/letter/__tests__/docxCompat.test.ts`. What it
covers:

- House paragraph styles (`OA Title`, `OA Section Heading`) instead of
  Word's Title and Heading styles. Before the fix the title and headings
  came in as plain text.
- Numbered clause headings with a paragraph of body text after each.
  Before the fix every clause was numbered "1.".
- The header's teal rule and small teal bold text, laid out as in Word.
  Before the fix it was one grey line of text.
- Line spacing: the standard terms are set at 1.42 lines. Before the fix
  Letter showed every line at its own 1.15, so the clauses sat closer
  together than in Word. Signature rows keep their least height (0.4").
  Both survive saving as Word.
- Each clause's text half an inch in, under its heading's text, as the
  paragraphs set it. Before the fix the text started at the margin, under
  the clause number. It survives saving as Word.
- The signature block's "EMPLOYER" and "EMPLOYEE" are in capitals, as
  their style sets them (Word's "All caps"), not as typed ("Employer").
- The header and footer distance (0.25" and 0.3" from the page edge).
  Before the fix Letter put the header 4px from the edge and the footer 4px
  from the bottom. Both now sit where Word puts them and save back.
- The footer's page number on its right tab stop. Before the fix Letter
  put pieces after a tab into its left, centre and right slots in turn, so
  "Page 1 of 5" sat in the middle and cut the footer text short ("(v…").
  Each tab now goes to the paragraph's own stops, on top of its style's
  (Word's Footer style has a centre and a right stop): the page number
  sits right, the text runs on, and both save back to Word.
- Each section's own header and footer. The letter has three sections
  (cover terms, standard terms, signature page), each starting on a new
  page with its own header. Before the fix Letter showed the last
  section's, "Signature Page", on page 1. Page 1 now shows "Cover Terms",
  each section break shows as a page break with the next section's header
  under it, printing gives each section's pages their own header and
  footer, and saving as Word writes the three sections back.
- Printing and saving as PDF: each section's header prints on every page
  of that section in Word's teal capitals with its rule, as in Word. Before
  the fix printing showed no header at all, only the footer line.
- The footer in its own 9pt dark grey (#494A4B), in the document's body
  font since it sets none, on screen, in print and saved back to Word,
  where Letter used its own lighter grey Arial. LibreOffice shows both the
  body and the footer in Arial here.
- Not yet: a later section's header shows on screen as one grey line, not
  in Word's teal capitals with its rule (page 1's does). Small capitals.

## tax-illustrative-cases.docx

"(V) Illustrative Cases" from Ireland's Budget 2007: worked examples of what
the budget changes mean for a waiter, a shop assistant, a retired couple and
families, each with a table of 2006 and 2007 figures (gross income, tax
credits, PRSI, net cash income). An accountant or tax adviser keeps files
like it. It's Apache POI's test file `IllustrativeCases.docx`, copied
unchanged from:

https://raw.githubusercontent.com/apache/poi/trunk/test-data/document/IllustrativeCases.docx

Licence: Apache License 2.0, as for the rest of Apache POI
(https://www.apache.org/licenses/LICENSE-2.0). The people in it are made-up
examples from a public government document, no one's personal details.
Letter tests it with `apps/letter/__tests__/docxCompat.test.ts`. What it
covers:

- Figures centred in their table cells, and justified body text. Before
  the fix Letter dropped all paragraph alignment.
- Tables whose labels are separate paragraphs and whose figures are lines
  of one paragraph, with no space after paragraphs (an old Word document's
  defaults). Before the fix Letter added its own space after each label, so
  labels and figures drifted apart row by row; it also dropped the blank
  first line of each label column.
- A wide label column and two narrow figure columns. Before the fix every
  column came out the same width.
- A Title style set to 10pt bold, used for "(V) ILLUSTRATIVE CASES".
  Before the fix it became a 26pt title.
- Paragraph indents: the title 1" in with its first line 1.5" in, and the
  first lines of the notes indented. Before the fix every paragraph started
  at the margin.
- Its Normal style's Perpetua as the document's font. Where the machine
  has no Perpetua, Times New Roman's widths stand in, as before.
- Each table's own width and alignment (Word's Table Properties): the
  case tables are 5.5" to 5.6" wide and centred. Before the fix Letter
  stretched every table across the full text width from the margin. Width
  and centring survive saving as Word, and a table's indent from the
  margin (w:tblInd) is read and saved the same way.
- Its length: 4 pages, as in Word. Before the fix it printed on 5. Letter
  added 8pt under every table, where Word adds none. Its blank lines were
  as tall as 11pt text where their paragraph marks are 8pt. And lines of
  Times New Roman text were measured in the body font too, so each one was
  a little taller.

## city-population-table.xlsx

A report an office administrator keeps: two Excel tables (Insert > Table)
of the world's largest cities and some smaller ones, with latitude,
longitude and population, a totals row under each, formulas that read the
tables by name (`=BigCity[[#Totals],[Population]]`), a pivot table and a
scatter chart. It's Apache POI's test file `DataTableCities.xlsx`, copied
unchanged from:

https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/DataTableCities.xlsx

Licence: Apache License 2.0, as for the rest of Apache POI
(https://www.apache.org/licenses/LICENSE-2.0). The figures are public
Wikipedia data about cities, no one's personal details. Cells tests it
with `apps/cells/__tests__/xlsxCompat.test.ts`. What it covers:

- Tables styled TableStyleMedium2: a header row filled in the theme's
  first accent colour with white bold text, and a bold totals row under a
  line. Before the fix Cells showed both tables as plain cells.
- Numbers with no alignment of their own ("General"). Before the fix
  Cells put every number on the left of its cell; Excel puts them on the
  right.
- Cells in the workbook's default font (Calibri 11). Before the fix every
  formatted number came out in 11px Calibri, smaller than the text beside
  it.
- Not yet: the scatter chart, and the pivot table's own style and number
  formats (its cached values show, as plain numbers).

## referral-letter.docx

A GP's referral letter to a cardiologist, the kind a doctor's practice
sends every day: a letterhead (practice name in colour, address on the
right) in a header shown on the first page only, a "continued" header for
later pages, a patient reference table with shaded labels, a results
table with a dark header row in white bold text, a medication list and a
page number in the footer.

No real medical letter was reachable in the public corpora the daily job
can download from (Apache POI, LibreOffice, docx4j, python-docx), so it's
built by `make_referral_letter.py` in this folder with python-docx, the
way a practice's Word template is laid out. Licence: written for this
repository (same licence as the code). The practice, doctors and patient
are made up; the NHS number is in the 999 range kept for testing.

Letter tests it with `apps/letter/__tests__/docxCompat.test.ts`. What it
covers:

- The first-page letterhead. Before the fix Letter dropped it and showed
  the "continued" header on page 1 instead. It is now page 1's own header,
  laid out as in Word (its table, colours and sizes), and later pages keep
  the "continued" line. It saves back to Word as the first-page header.
- A table without lines (the letterhead). Before the fix every table got
  grid lines; Word's borderless tables now show faint guides on screen,
  print without lines and save back without borders.
- Cell shading. Before the fix every fill was dropped, leaving the white
  header text of the results table unreadable.
- Run colours and sizes (the 16pt navy practice name, white header text).
  Before the fix all text came out black at body size.
- Paragraph spacing from the table style ("Table Grid" has none). Before
  the fix each cell had 10pt below its text, doubling the rows' height.
- Empty paragraphs written as `<w:p/>`. Before the fix these blank lines
  were dropped.
- "Table Grid" now draws its black lines from the style, as Word does,
  instead of Letter's grey grid.
- Word's cell margins (0.19 cm either side, none above or below) instead
  of Letter's padding. Before the fix each table row was a few points taller
  than Word's, pushing the letter onto a longer page.
- Calibri on machines without it (Macs and phones without Office): Letter
  ships Carlito, a free font with Calibri's widths, and uses it under
  Calibri's name, so lines wrap where Word wraps them. Before the fix the
  browser's own stand-in made the letter run onto more lines.
- The letterhead sits at the file's header distance, 0.5" from the top
  of the page (Layout > Margins > Header). Before the fix Letter worked out
  its own place from the top margin and put it 0.15 cm from the edge, so
  the practice name sat high and the letter's text rose with it. The
  footer sits at its 0.5" too, and both survive saving as Word.
- Printing and saving as PDF: page 1's own footer ("Page 1", centred, in
  Calibri) prints on page 1, as in Word. Before the fix "Different first
  page" left page 1 with no footer at all in print.
- The later pages' one-line header and page number in Calibri, as the file
  sets, on screen, in print and saved back to Word. Before the fix they
  were Letter's grey 9pt Arial.
- Its length: one page, as in Word. Before the fix it printed on two.
  Letter added 8pt under each table and 2pt between the medication list's
  items, where Word's List Bullet style adds none ("don't add space
  between paragraphs of the same style") and 10pt after the last. The
  13pt headings had lines as tall as Letter's 16pt ones. In print the
  letterhead also took 18pt more below it, from the small-screen layout
  (a printed A4 page is narrower than 840px) and the band's own padding.

## invoice-template.xlsx

A blank sales invoice of the kind a bookkeeper or small business keeps
and fills in each month: company block, bill-to and invoice number, ten
bordered line-item rows with a dark header, formulas for each amount, the
subtotal, tax and total, a yellow input cell for the tax rate, and payment
details. It's `free-invoice-template.xlsx` from the ub3248/free-invoice-templates
repository, copied unchanged from:

https://raw.githubusercontent.com/ub3248/free-invoice-templates/main/templates/free-invoice-template.xlsx

Licence: CC0 1.0 (public domain dedication), as the repository's LICENSE
says. It holds placeholders only ("Your Company Name", "Customer name"),
no one's details. Cells tests it with
`apps/cells/__tests__/xlsxCompat.test.ts`. What it covers:

- Cell borders. Before the fix Cells read no borders from .xlsx files at
  all (nor wrote them), so the printed invoice had no table lines. They
  now show as 1px lines in the file's colours, print, and save back.
- Empty cells that only have a style (the blank Description, Qty and Rate
  cells of each line). Before the fix they were skipped, losing their
  borders and fills.
- Printing text that runs over empty cells ("Your Company Name" in a
  narrow column A). Before the fix the printed page cut it at the cell
  edge ("Your C").
- Its thin borders stay thin: Cells keeps a line style only for the other
  Excel styles (see monthly-cash-flow.xlsx and startup-cap-table.xlsx),
  and saves these back as thin.
- Its page margins (0.75" at the sides, 1" top and bottom) print as in
  Excel, where Cells used its own 1.5 cm, and save back. The file sets no
  print area or scale.
- Not yet: fonts without a name in the file.

## association-statutes.docx

The statutes (estatutos) of a Portuguese trade association, the Conselho
Nacional da Indústria do Golfe: the kind of document a lawyer drafts and
files for a client. Chapters and numbered articles, lettered items
("a)", tab, text), a logo in the header and a footer with the title in the
centre and the page number on the right, with nothing on the first page.
It names an organisation only, no people.

- Source: Apache POI test data,
  https://raw.githubusercontent.com/apache/poi/trunk/test-data/document/Bug51170.docx
- Licence: Apache License 2.0 (Apache POI).

What it checks:

- The footer's alignment. Before the fix Letter put all header and footer
  text on the left, so the centred title sat on the left (cut short) and
  the page number, which Word floats right in a frame, was lost behind it.
  Now the text keeps its position (left, centre or right) and the frame's
  side gives the page number's; both save back to Word.
- Tabs. The lettered items use a tab after "a)". Letter kept the tab but
  drew it four spaces wide; it now uses Word's default tab stops, every
  1.27cm, on screen and in HTML exports.
- The logo in the header, at Word's size, and the footer's centred title
  with the page number on the right (Word's frame), laid out as in Word.
  Page 1 shows neither, as in Word ("Different first page" with no
  first-page header).
- "At least 1pt" line spacing on every paragraph shows as single lines,
  and saves back as the same "at least" spacing.
- The page number's frame. Before the fix it showed on its own line above
  the title on screen, and lost its frame when saved as Word. Now the title
  sits beside it as in Word, on screen and in print (in Calibri, where
  print used Letter's grey 9pt Arial), and it saves back as a frame.

## offboarding-checklist.xlsx

An employee offboarding checklist, the workbook an office or HR
administrator fills in when someone leaves: a "Departure" sheet of fields,
an 18-step "Checklist" sheet (owner, evidence, done on, done by) with
wrapped text in every row, a frozen header row with a filter, a landscape
page and a footer, and a "How to use" sheet. Every company detail is a
placeholder such as [Company name]; there is no personal data.

- Source: polaralabs/soc2-policy-templates, `templates/offboarding-checklist-template.xlsx`
  (https://github.com/polaralabs/soc2-policy-templates, commit ab003d8).
- Licence: Creative Commons Attribution 4.0 International (CC BY 4.0),
  © Polara Labs. Kept unchanged.

What it checks:

- Rows that grow for wrapped text. The file sets no height on the
  checklist rows, so Excel and LibreOffice make each tall enough for its
  wrapped step. Before the fix Cells kept them one line high and cut the
  second line off; now they fit. Heights the file does set stay.
- The page setup. Before the fix Cells printed the sheet in portrait with
  its own header (the sheet name) and footer. It now keeps the file's
  landscape orientation and its footer ("[Company name] | Employee
  Offboarding Checklist" on the left, "Page &P of &N" on the right),
  prints them and saves them back.
- Excel's "Fit to 1 page wide" and the sheet's margins (0.7" and 0.75")
  are read, printed and saved back. Before, Cells used its own fit to
  width and 1.5 cm margins whatever the file said.
- Not yet: fonts, colours and pictures in headers and footers.

## consulting-invoice.docx

A blank consulting invoice in Word, the kind an accountant or bookkeeper
keeps as a template: invoice number, dates, engagement and period, "From"
and "Bill to" with blank lines to fill in, a 16-line table (description,
hours, hourly rate, amount) with a light rule under each line, then
subtotal, tax, total, payment details and notes. It is a bare package
(document.xml alone, no styles part), as some generators write.

- Source: dk-labs-io/invoice-templates, `templates/en/invoice-template-consulting.docx`
  (https://github.com/dk-labs-io/invoice-templates, commit ff955a3).
- Licence: CC0 1.0 (public domain). Kept unchanged.

What it checks:

- Blank lines. The empty paragraphs under "From" and "Bill to" (space to
  write the addresses) had no height in Letter, so the headings ran
  together. Each now keeps a line, and saving as Word writes one empty
  paragraph for each (before, an extra line break doubled it).
- Cell lines (w:tcBorders). The rule under each line of the table was
  lost, and the table showed as borderless guides. Each cell now keeps its
  own lines in their colour, and they save back to Word.
- Its body font. With no styles part Word falls back to its built-in
  Calibri, but Letter used its own Arial, so the labels and empty lines
  were in Arial. Letter now takes Calibri as the document's font (since the
  default font daily) and saves it as the file's default.
- Its 10pt lines (Word's size for a file with no styles): each line is now
  as tall as 10pt text, where Letter made it as tall as its own 11pt.
  LibreOffice prints a file with no styles in 12pt, so its copy runs
  longer than Letter's and Word's.

## clinic-rota.xlsx

A GP practice's weekly clinic rota and vaccine fridge temperature log, the
kind of workbook a practice manager or nurse keeps. The "Rota" sheet has a
long-form week date ("Monday 2 March 2026"), day headers in "ddd d mmm",
merged session cells, role fills, a dropdown on every slot and a landscape
page with a footer. The "Fridge log" sheet records readings with UK dates
(dd/mm/yyyy), 24-hour times (hh:mm), temperatures in `0.0 "°C"`, a
red rule for readings outside 2–8 °C and IF/MIN/MAX/AVERAGE formulas.

- Source: generated by `make_clinic_rota.py` (openpyxl) in this folder. No
  real clinical workbook with a licence that allows keeping it here was
  reachable, so this is a fallback built to look like one. "Riverside
  Medical Practice" is fictional, and the rota names roles (GP, Nurse,
  HCA), not people; there is no personal data.
- Licence: written for this repository, same licence as the code.

What it checks:

- Custom date and time formats. Before the fix Cells turned every date
  code into its own short date in the US order, so the fridge log's
  02/03/2026 (2 March) read as 03/02/2026, "Monday 2 March 2026" and
  "Mon 2 Mar" became 03/02/2026, and 08:15 became 8:15 AM. Cells now
  keeps the file's code and shows it as Excel does (day and month names,
  day/month order, 24-hour or AM/PM clock, elapsed [h]:mm) and saves it
  back. Excel's built-in locale formats (m/d/yyyy, mm-dd-yy) still follow
  the reader's locale.
- The rota's "Rows to repeat at top" (row 4, the day headers) repeats on
  every printed page, with the title rows above it printed once, before
  it. Before, Cells repeated only frozen rows. The setting survives saving.
- Not yet: the dropdown arrow shows on every validated cell, not only the
  selected one.

## master-services-agreement.docx

A US law firm's master services agreement for a software platform, as a
lawyer keeps it: 17 pages of numbered clauses (1. DEFINITIONS, 1.1 … 1.22,
then 2.1, 6.2 (a) and (b) …), with 12pt between clauses, bracketed
placeholders highlighted in yellow, and headers and footers. The parties
are placeholders ([Company], [Customer]); there is no personal data.

- Source: General-Legal/legal-templates,
  `docx-originals/master-services-agreement-msa.docx`
  (https://github.com/General-Legal/legal-templates, commit bac15c1).
- Licence: CC0 1.0 Universal (public domain dedication). Kept unchanged
  except that the author's name in `docProps/core.xml` was replaced with
  "General Legal".

What it checks:

- Clause numbers. Word's list levels "%1.%2" and "(%3)" show 1.1, 1.12,
  7.2 and (a), (b). Before the fix Letter numbered every level 1. 2. 3.
  and a. b., so "1.12" read as "12." and a cross-reference to clause 7.2
  matched nothing. They now show as in Word and save back as Word's own
  levels.
- A blank line inside the definitions (between 1.14 and 1.15) no longer
  restarts the clause as "15." under a stray bullet.
- The 12pt space each clause sets after itself now shows between list
  items (List Paragraph items, which ask for no space, stay close).
- Single lines in Calibri, the theme's body font (Word's "Calibri
  (Body)"). Before the fix the theme was never read, so the font and its
  line height fell back to Letter's.
- Its fonts keep their widths on machines without them (Tinos and Carlito
  stand in for Times New Roman and Calibri). With the browser's own
  stand-in the agreement ran about a fifth longer, a few pages more.
- The header and footer distance (0.5" and 0.3"): the page-number footer
  sits 0.3" from the bottom, where Letter used to put it at 4px. Saving as
  Word keeps both.
- Word's clause indents. The numbering puts "1." at the margin and each
  "1.1" half an inch in, with the text wrapping back to the margin. Before
  the fix every clause showed in Letter's hanging indent, numbers in the
  gap and the text in a column 0.5" in, so each clause ran a line or two
  longer. They now follow the numbering's own indents and save back to
  Word with them.
- The tab after each clause number. Before the fix Letter put a space
  after "1.1", so the defined term started right after the number. It now
  tabs to Word's next 0.5" stop, as in Word ("1." at the margin, its text
  at 0.5"; "1.1" at 0.5", its text at 1").
- The clause numbers' own look. The numbering level makes "1." bold small
  capitals and "1.1" and "(a)" bold, in 11pt Calibri. Before the fix every
  number showed in the item's plain text. Each list now carries its
  numbers' weight, capitals, font, size and colour, and saving as Word
  writes them back into the numbering.
- The document's own font. Its Normal style is Times New Roman 12pt, set
  over the theme's Calibri; text with no font of its own (empty lines, new
  typing) was in Letter's Arial. It now takes Times New Roman, and saving
  as Word writes it as the default font.
- The footer's "|" in 8pt Times New Roman, as the file sets, where Letter
  used its grey 9pt Arial. It saves back to Word the same way.
- Blank lines as tall as their paragraph marks' size, which Word uses for
  an empty paragraph, where Letter used its own 11pt.
- Not yet: the document's default size (12pt) for text with no size of its
  own. Lines also wrap a little differently from LibreOffice's (clause 1.3
  fits on one line in Letter), so Letter prints 14 pages where LibreOffice
  prints 17.

## monthly-cash-flow.xlsx

An outsourced accounting firm's monthly statement of cash flows template,
the workbook its staff fill for each client every month: an indirect-method
"Cash Flow" sheet (twelve months and a year-to-date column, subtotals with
accounting number formats, a reviewed-by dropdown, a landscape page) and a
"Summary" sheet that pulls the totals across and draws them in a combined
chart (net change as columns, ending cash as a line on a second axis), with
a note box under it. It is the blank template, before any client's figures
go in; every name in it is made up and there is no personal data.

- Source: AlexKurinets/quickbooks-excel-cash-flow-automation,
  `templates/monthly-cash-flow.xlsx`
  (https://github.com/AlexKurinets/quickbooks-excel-cash-flow-automation,
  commit a16e937).
- Licence: MIT, © 2026 Alex Kurinets. Kept unchanged.

What it checks:

- Charts. Before the fix Cells dropped every chart in an Excel file, so the
  Summary sheet opened as a table with nothing beside it. It now reads the
  file's charts (column, bar, line, area, pie and doughnut, and combinations
  of them, with a second value axis, stacking, titles, legends, gridlines,
  series colours and the axis number format) and draws each one where the
  file anchors it, plotting the live cells, so typing figures into the cash
  flow sheet moves the chart.
- Text boxes. The note "Prepared from the client's QuickBooks Online
  records…" shows where the file puts it, in italic 9pt.
- Border styles. Before the fix every border was a thin line, so the
  double line under "Cash at end of period" showed as a single one. Cells
  now keeps each side's Excel style and draws double as two lines, medium
  as 2px, thick as 3px, and dashed, dotted and hair lines as dashes. They
  print (3px double in CSS) and save back to .xlsx with their style.
- Not yet: charts and text boxes are drawn but can't be selected, moved or
  edited, and saving as .xlsx doesn't write them back (they stay in Cells'
  own copy of the workbook).

## startup-cap-table.xlsx

The Debt-Equity Model: the cap table a startup law firm keeps for a
client before its Series A. Ten sheets track founders' stock and
vesting, options, SAFEs and convertible notes, the Series A pro forma, the
post-money cap table and exit waterfalls. The notes convert at a price
that depends on how many shares they convert into, so the model's
formulas go round in a loop, and the file turns on Excel's iterative
calculation to work them out. From Blue Heron Ventures' open-sourced model,
used at the startup law firm O&A, P.C.
(https://github.com/ikoniaris/debtequitymodel, `oa_debt_equity_model.xlsx`,
CC0 1.0). The holders are placeholders ("Founder #1", "Note Holder #1")
and the contact sheets are empty. The only change is a person's name in
the file properties (last modified by), replaced with "Blue Heron
Ventures".

What it checks:

- The circular formulas are iterated as Excel does (up to 100 times, until
  nothing moves more than 0.001), starting from the values the file saved,
  instead of showing #CIRC!. The Series A price is $1.76, and the two SAFEs
  convert into 75,687 and 454,122 shares, as in Excel. Changing the new
  money works the loop out again. The setting and the formulas' last
  results survive saving.
- Zero amounts in accounting formats show Excel's dash, not "-0".
- "Today" (=NOW()) shows its date and time, not "12/12/26 h:12" (ExcelJS
  reads Excel's built-in date-and-time format with a literal h).
- Medium borders. The boxes round the pre-money capitalization, the
  inputs on the Series A tab and the waterfall cells were thin lines, and
  a box whose top row has no values (Post Money Cap Table, row 5) lost its
  top and sides there, because Cells skipped rows with no values (and their
  heights: row 3's spacer is now as tall as in Excel). They now show at
  Excel's 2px, print and save back as medium.
- Accounting formats (`_("$"* #,##0_)`): the "*" fill spreads the text
  across the cell, so "$" sits at the cell's left and the amount (or the
  zero dash) at its right, as in Excel, on screen and in print. Before,
  "$-" and "$20,000" sat together. It works in the notes' Principal
  column too, which the file sets to left-aligned and wrapped, as Excel
  ignores both for a fill. Find, copy and filters still see one line
  ("$20,000"), and the format code saves back unchanged.
- Print setup. "SAFEs & Notes" prints its print area (A1:Q32) fitted on
  one page with its 0.25" side margins. Before, Cells printed every column
  up to W, the helper columns too, at a smaller size. Sheets set to "Adjust
  to" a percentage (Post Money Cap Table at 85%) print at it, and "Fit to 1
  page wide" sheets fit the width. All of it saves back to Excel. Not yet:
  Cells never splits columns across pages. Excel prints Post Money's columns
  E to H on a second page at 85%, but Cells' text is smaller, so they all
  fit on one.
- Not yet: Cells has no setting of its own to turn iteration on or off. It
  follows the file, and a workbook that doesn't ask for it still shows
  #CIRC!.

## visa-application-form.docx

The Consulate General of Brazil in San Francisco's visa application form,
blank: the kind of form an office administrator fills in for a colleague's
business trip. It is one page of dense tables (fields whose rows split the
page into different columns, tick boxes, a photo box, a "for official use
only" block) in Times New Roman 10pt, with a footnote. Copied unchanged
from Apache POI's test files, `test-data/document/form_footnotes.docx`
(https://github.com/apache/poi, Apache License 2.0). It is an empty
government form with no one's personal details.

What it checks:

- Text shows in the document's own font and size (Times New Roman 10pt,
  from the document defaults), not Letter's Arial 11pt. A run's own font
  still wins (the letterhead is in Arial). Body text fonts from the theme
  (Word's "Calibri (Body)") and Normal's size count too. Both survive
  saving as Word.
- Every column keeps Word's width, also when the first row joins columns:
  "Father's:" sits in a column as wide as Word's, not squeezed to three
  letters a line. The widths survive saving as Word.
- Cell margins (Word's 0.19 cm either side, none above or below) and row
  heights. Before the fix Letter's own cell padding made the form half as
  long again as Word's; it is now within a third.
- Times New Roman and Arial keep their widths on machines without them
  (Tinos and Arimo stand in). With the browser's own stand-ins the form
  ran about a tenth longer.
- Paragraphs in heading styles ("VISA APPLICATION FORM", "Attach photo
  here") are black, as their styles leave them, not Letter's grey for
  small headings.
- The space under its tables and its blank lines as Word sets them (see
  the tax cases). Page 1 now ends 31pt below LibreOffice's, not 173pt.
- Not yet: rows are still taller than Word's where the form joins cells
  down a column (section 11 against 12 to 16), so it still prints on 3
  pages, not 2. The footnote mark shows in the letterhead.

## clinic-report.docx

A hospital outpatient clinic's report to a patient's GP: the letter a
doctor writes after every clinic visit. No real one was reachable in the
public corpora the daily job can download from (Apache POI, LibreOffice,
docx4j and python-docx hold small test files, not clinic letters), so
`make_clinic_report.py` builds it the way a hospital's Word template looks:
a logo and the clinic's address in the header, "Page X of Y" in the footer,
Word's own heading styles, patient details on a tab stop with dotted
leaders, a results table, a numbered plan and a signature block. The
patient, doctors and clinic are made up. Run it with
`python3 test/fixtures/compat/make_clinic_report.py` (it needs python-docx
and Pillow).

What it checks:

- Headings look like Word's: the colour, size and font their style sets
  (14pt and 13pt blue in the theme's heading font), not Letter's own black
  20pt Arial. Letter's own files keep their headings as they are. The look
  survives saving as Word.
- "Patient ........ Ms Jane Sample": a paragraph's own left tab stop lines
  the values up where Word does, and its dotted, dashed or underlined
  leader fills the gap. Both survive saving as Word.
- The header and footer as Word lays them out: the logo at Word's 1.4 cm,
  both header lines, the teal rule under them, and the footer's two lines
  with "Page X of Y" on the right. Before the fix Letter showed one grey
  line of text. They survive saving as Word.
- The results table's style ("Light Grid Accent 1"): blue lines, a bold
  header row and first column, and shaded banded rows. Before the fix it
  showed as a plain grey grid.
- Word's spacing: 24pt above the title and 10pt above each heading with
  nothing below, as the template sets, and Normal's 1.15 lines measured in
  Calibri's own line height (1.22 times its size), so the page runs the
  same length as in Word. Before the fix Letter used its own heading
  spacing and 1.15 times the font size. The results table's cells have
  Word's margins (0.19 cm either side, none above or below) and its style's
  single lines. All of it survives saving as Word.
- Calibri and Cambria (the theme's fonts) keep their widths on machines
  without them: Letter falls back to Carlito and Caladea, free fonts made
  to the same widths, instead of the browser's own sans-serif.
- The header distance, 1 cm: the logo and address band start where Word
  starts them, not at Letter's 1.15 cm, and the footer sits at its 0.5".
- Printing and saving as PDF: the letterhead (logo, both lines, the teal
  rule) prints at the top of every page as in Word, from the 1 cm header
  distance, where Letter printed one grey line of text. The report still
  fits on one page.
- Printing the footer: "Confidential: patient information" and, on the line
  under it on the right, "Page X of Y", both in 8.5pt Calibri as in Word,
  with real page numbers. Before the fix print squeezed them onto one line
  of grey 9pt Arial.
- Not yet: centre and right tab stops.
  LibreOffice gives the table cells Normal's 1.15 lines; Word, like Letter,
  uses the table style's single lines.

## financial-summary.docx

An accountant's quarterly summary for a small company client: a profit and
loss table, the bank balances, the VAT return boxes and a list of actions,
each in one of Word's built-in table styles. No such file with a licence
that allows keeping a copy was found (LibreOffice's table style tests are
synthetic), so `make_financial_summary.py` builds it with python-docx, from
the table styles in python-docx's default template, which come from Word.
The bakery, the firm and the figures are made up. Run it with
`python3 test/fixtures/compat/make_financial_summary.py`.

What it checks:

- Table styles read from styles.xml: the header row's fill, white bold
  text, banded rows, a bold first column and total row, and the style's
  coloured lines, only on the sides the style draws. Which parts apply
  comes from each table's tblLook ("Header row", "Banded rows", "First
  column"). Before the fix every styled table showed as a plain grey grid
  with no fills and no bold.
- A style based on another one (Word's `basedOn`), and tables inside cells.
- A cell's own lines over its style's: a double line under the VAT total
  and a thick blue rule under the actions header. Before the fix both were
  thin lines. Fills, lines and their styles survive saving as Word.
- Cell margins and row heights from the table and its style (Word's 0.19
  cm either side) since the spacing daily.
- Calibri, its Normal style's font, for text with no font of its own,
  where Letter used Arial.
- No space under its tables, as in Word. Before the fix Letter added 8pt
  under each, so the page ran 41pt longer than LibreOffice's. It is now
  within 3pt.
- Not yet: the style's paragraph spacing and fonts in its parts, and
  diagonal lines.

## board-minutes.docx

A charity's board meeting minutes, written on Word's own template: the
kind of file a trustee or office administrator keeps for every meeting. No
minutes .docx with a licence that allows keeping a copy was reachable in
the public corpora the daily job can download from, so
`make_board_minutes.py` builds it with python-docx, whose default template
carries Word's built-in styles. All the look comes from the styles, as it
does when someone picks a style from Word's gallery: Title, Subtitle
(italic), Heading 1 to 3 (bold blue), Heading 4 (bold italic), Heading 5
and 6 (not bold, Heading 6 italic), Quote (italic) and Intense Quote (bold
italic) for the resolution, and two house styles, "Motion" in bold small
capitals and "Attendees" in capitals. The charity and the people are made
up. Run it with `python3 test/fixtures/compat/make_board_minutes.py` (it
needs python-docx).

What it checks:

- Bold, italic, capitals and small capitals that a paragraph style sets
  show as in Word: the subtitle and quotes in italic, the motion in bold
  small capitals, the attendees in capitals. A heading whose style isn't
  bold isn't bold in Letter (Letter's own headings are). All of it
  survives saving as Word.
- Intense Quote's indents from its style (0.65" on both sides), beside its
  space above and below. Before the fix it ran the full width. They survive
  saving as Word.
- Body text with no font of its own in Cambria, the theme's body font, as
  in Word, where Letter used Arial. It saves back as the default font.
- Its length: headings' lines measured in their own size, not Letter's
  heading sizes. Before the fix page 1 ran 44pt longer than LibreOffice's;
  it is now within 3pt.
- Not yet: the line under the title and under Intense Quote (a style's
  border).
