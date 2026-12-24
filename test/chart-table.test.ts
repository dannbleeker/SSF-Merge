/**
 * The Excel table PowerPoint lays over a chart's data.
 *
 * It names every column twice — in the header cell and in its own part — and
 * Excel repairs a workbook where the two differ. Nothing about the deck or the
 * chart shows it: the dialog is what a recipient gets for pressing Edit Data.
 */
import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { Pkg } from "../src/core/pptx/pkg.js";
import { prepareBlock } from "../src/core/merge/prepare.js";
import { buildPlan } from "../src/core/merge/plan.js";
import { runPlan } from "../src/core/merge/run.js";
import { toRecordSet } from "../src/core/data/recordset.js";
import { makeDeck } from "./fixtures/deck.js";

const S = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const TABLE = "xl/tables/table1.xml";
const SHEET = "xl/worksheets/sheet1.xml";

/** Merge one row through a chart whose sheet carries a table with these headers. */
async function merged(
  headers: string[],
  row: Record<string, string>,
  tableAttrs = "",
  typesEnd = "</Types>",
): Promise<JSZip> {
  const bytes = await makeDeck([{ paragraphs: [["{{Name}}"]], chart: { title: "T", workbook: headers } }]);
  const outer = await JSZip.loadAsync(bytes);
  const path = Object.keys(outer.files).find((n) => n.endsWith(".xlsx"))!;
  const book = await JSZip.loadAsync(await outer.file(path)!.async("uint8array"));
  const cells = headers.map((_, i) => `<c r="${"ABCDEF"[i]}1" t="s"><v>${i}</v></c>`).join("");
  book.file(
    SHEET,
    `<worksheet ${S} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1">${cells}</row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`,
  );
  book.file(
    "xl/worksheets/_rels/sheet1.xml.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>`,
  );
  book.file(
    TABLE,
    `<table ${S} id="1" name="Table1" displayName="Table1" ref="A1:${"ABCDEF"[headers.length - 1]}4"${tableAttrs}><tableColumns count="${headers.length}">` +
      headers.map((h, i) => `<tableColumn id="${i + 1}" name="${h}"/>`).join("") +
      `</tableColumns></table>`,
  );
  const types = await book.file("[Content_Types].xml")!.async("string");
  book.file(
    "[Content_Types].xml",
    types.replace(
      "</Types>",
      `<Override PartName="/${TABLE}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>${typesEnd}`,
    ),
  );
  outer.file(path, await book.generateAsync({ type: "uint8array" }));

  const pkg = await Pkg.open(await outer.generateAsync({ type: "uint8array" }));
  const records = toRecordSet([Object.keys(row), Object.values(row)]);
  const prepared = await prepareBlock(pkg, { from: 1, to: 1, offsetInPackage: 0 }, "t");
  if (!prepared.ok) throw new Error(prepared.why);
  await runPlan(pkg, buildPlan(prepared.block, records, { runId: "t" }), records);
  const copy = pkg.partNames().filter((n) => n.endsWith(".xlsx") && n !== path)[0]!;
  return JSZip.loadAsync(await pkg.bytes(copy));
}

const names = async (book: JSZip) =>
  [...(await book.file(TABLE)!.async("string")).matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map((m) => m[1]);

describe("the table over a chart's data", () => {
  it("names its columns what the merged header cells say", async () => {
    const book = await merged(["{{Region}} sales", "Plain"], { Name: "Ada", Region: 'R&D "North"' });
    expect(await names(book)).toEqual(["R&amp;D &quot;North&quot; sales", "Plain"]);
  });

  it("keeps a placeholder in both places when no column fills it", async () => {
    const book = await merged(["{{Region}}", "{{Nowhere}}"], { Name: "Ada", Region: "Nordics" });
    expect(await names(book)).toEqual(["Nordics", "{{Nowhere}}"]);
  });

  it.each([
    ["two headers merge to one name", { Name: "Ada", A: "Same", B: "same" }],
    ["a header merges to nothing", { Name: "Ada", A: "Same", B: "" }],
  ])("comes off, whole, when %s", async (_why, row) => {
    const book = await merged(["{{A}}", "{{B}}"], row);
    expect(book.file(TABLE)).toBeNull();
    expect(await book.file(SHEET)!.async("string")).not.toContain("tablePart");
    expect(await book.file("xl/worksheets/_rels/sheet1.xml.rels")!.async("string")).not.toContain("table1");
    expect(await book.file("[Content_Types].xml")!.async("string")).not.toContain("table1");
  });

  it("does not stop the merge when the workbook's own type list cannot be read", async () => {
    const book = await merged(["{{A}}", "{{B}}"], { Name: "Ada", A: "Same", B: "same" }, "", "<unclosed");
    expect(book.file(TABLE)).toBeNull();
    expect(await book.file("xl/sharedStrings.xml")!.async("string")).toContain("Same");
  });

  it("is left alone when it has no header row", async () => {
    const book = await merged(["{{Region}}"], { Name: "Ada", Region: "Nordics" }, ' headerRowCount="0"');
    expect(await names(book)).toEqual(["{{Region}}"]);
  });
});
