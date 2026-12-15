export type { OpcPackage, PartEntry, TextEdit, XmlElementSpan, XmlIndex } from "./types.js";
export { openPackage, decodeXmlText } from "./package.js";
export { indexXml } from "./xml-index.js";
export { addRemoveEntries, type AddedEntry } from "./entries.js";
export { readEntryData } from "./zip-read.js";
