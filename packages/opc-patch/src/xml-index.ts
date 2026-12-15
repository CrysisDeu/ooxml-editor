import { SaxesParser } from "saxes";
import type { XmlElementSpan, XmlIndex } from "./types.js";

interface MutableSpan {
  index: number;
  name: string;
  attributes: Record<string, string>;
  start: number;
  end: number;
  contentStart: number;
  contentEnd: number;
  selfClosing: boolean;
  parent: number;
  depth: number;
}

/**
 * Locate every element of an XML text with its source offsets.
 *
 * saxes is a conforming, non-validating parser that reports `position` as a
 * UTF-16 offset into the input. Start offsets are recovered from the "<" just
 * before the position where saxes reports a tag, which is exact because a tag
 * name cannot contain "<". Throws on malformed XML.
 */
export function indexXml(text: string): XmlIndex {
  const parser = new SaxesParser({ xmlns: false, position: true });
  const elements: MutableSpan[] = [];
  const stack: MutableSpan[] = [];
  let error: Error | undefined;

  parser.on("error", (e) => {
    error ??= e;
  });
  parser.on("opentag", (tag) => {
    const tagEnd = parser.position;
    const start = text.lastIndexOf("<", tagEnd - 1);
    const parent = stack[stack.length - 1];
    const attributes: Record<string, string> = {};
    for (const [k, v] of Object.entries(tag.attributes)) attributes[k] = String(v);
    const span: MutableSpan = {
      index: elements.length,
      name: tag.name,
      attributes,
      start,
      end: tagEnd,
      contentStart: tagEnd,
      contentEnd: tagEnd,
      selfClosing: tag.isSelfClosing,
      parent: parent ? parent.index : -1,
      depth: stack.length,
    };
    elements.push(span);
    stack.push(span);
  });
  parser.on("closetag", (tag) => {
    const span = stack.pop();
    if (!span || span.name !== tag.name) {
      error ??= new Error(`unbalanced close tag ${tag.name}`);
      return;
    }
    if (!tag.isSelfClosing) {
      span.end = parser.position;
      span.contentEnd = text.lastIndexOf("</", span.end - 1);
    }
  });
  parser.write(text).close();
  if (error) throw error;

  const childLists = new Map<number, XmlElementSpan[]>();
  for (const el of elements) {
    if (el.parent < 0) continue;
    let list = childLists.get(el.parent);
    if (!list) childLists.set(el.parent, (list = []));
    list.push(el);
  }
  return {
    text,
    elements,
    children: (el) => childLists.get(el.index) ?? [],
  };
}
