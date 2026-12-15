/**
 * A styles part for a workbook that has none (p-xlsx: POI 56278.xlsx, 59021.xlsx).
 *
 * The styles part is optional (ECMA-376 Part 1, 12.3.20: "zero or one"); without it every cell uses
 * the defaults Excel writes as style 0. Before the first formatting step the editor adds the stylesheet
 * Excel writes for a new workbook (style 0 = those defaults, so no cell looks different), with its
 * relationship from the workbook and its Override. The step then adds its entries to that part as
 * usual; the part is declared as added, the relationship and the Override by their keys.
 */
import { openPackage, type OpcPackage } from "@ooxml-editor/opc-patch";
import { escapeAttr, local } from "./a1.js";
import { declare, Intents, type DeclaredEdit } from "./declare.js";
import { addRemoveEntries } from "./package-io.js";
import { RefusedEdit } from "./refused.js";
import { partNameIn, readRels, relsPartName, slashed, type WorkbookXml } from "./workbook.js";

const STYLES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
const STYLES_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
const SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STYLESHEET =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="${SML}">` +
  `<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>` +
  `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
  `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
  `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
  `<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>` +
  `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
  `</styleSheet>`;

const prefixOf = (name: string) => (name.includes(":") ? name.slice(0, name.indexOf(":") + 1) : "");

/** The package with a new styles part, and the declarations that add it (relative to `bytes`). */
export async function withStylesPart(bytes: Uint8Array, wb: WorkbookXml): Promise<{ bytes: Uint8Array; part: string; editSet: DeclaredEdit[] }> {
  const pkg: OpcPackage = await openPackage(bytes);
  const dir = slashed(wb.workbookPart).replace(/[^/]*$/, "");
  // A styles relationship whose part is missing (review 6, finding 7; POI 59021): the part goes where it points.
  const old = (await readRels(pkg, wb.workbookPart)).find((r) => !r.external && r.type.endsWith("/styles"));
  let part = old ? slashed(old.target) : `${dir}styles.xml`;
  if (!old) for (let k = 2; partNameIn(pkg, part); k++) part = `${dir}styles${k}.xml`;
  const relsPart = relsPartName(pkg, wb.workbookPart);
  const ctPart = partNameIn(pkg, "[Content_Types].xml") ?? "[Content_Types].xml";
  if (!pkg.entries.some((e) => e.name === relsPart)) throw new RefusedEdit(`This workbook has no ${relsPart}; a styles part cannot be added, so formatting is not supported.`);
  const intents = new Intents();
  const originals = new Map<string, string>();
  if (!old) {
    const ids = new Set((await readRels(pkg, wb.workbookPart)).map((r) => r.id));
    let n = ids.size + 1;
    while (ids.has(`rId${n}`)) n++;
    const rid = `rId${n}`;
    const relIdx = await pkg.indexXml(relsPart);
    const relRoot = relIdx.elements[0]!;
    originals.set(relsPart, relIdx.text);
    await pkg.editPart(relsPart, [{ start: relRoot.contentEnd, end: relRoot.contentEnd, insert: `<${prefixOf(relRoot.name)}Relationship Id="${rid}" Type="${STYLES_REL}" Target="${escapeAttr(part.slice(dir.length))}"/>` }]);
    intents.key(relsPart, `rel:${rid}`);
    intents.append(relsPart);
  }
  const ctIdx = await pkg.indexXml(ctPart);
  const ctRoot = ctIdx.elements[0]!;
  if (!ctIdx.elements.some((e) => local(e.name) === "Override" && (e.attributes.PartName ?? "").toLowerCase() === `/${part}`.toLowerCase())) {
    originals.set(ctPart, ctIdx.text);
    await pkg.editPart(ctPart, [{ start: ctRoot.contentEnd, end: ctRoot.contentEnd, insert: `<${prefixOf(ctRoot.name)}Override PartName="/${part}" ContentType="${STYLES_CT}"/>` }]);
    intents.key(ctPart, `override:/${part}`);
    intents.append(ctPart);
  }
  const editSet: DeclaredEdit[] = [];
  for (const p of pkg.editedParts) editSet.push(declare(p, originals.get(p)!, await pkg.readText(p), intents.for(p)));
  return { bytes: await addRemoveEntries(await pkg.save(), [{ name: part, text: STYLESHEET }], []), part, editSet };
}
