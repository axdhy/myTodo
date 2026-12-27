import { parseDocument } from "htmlparser2";
import { sanitizeNote } from "./notes.js";
import type { Fields } from "./sync-engine.js";

export const stepNotePrefix = "myTodo.stepNote:";
export const stepNotesSeparator = "------------步骤描述";
const header = "[myTodo-StepNotes:v1]";
const end = "[myTodo-EndStepNotes]";
type Node = ReturnType<typeof parseDocument>["children"][number];
function text(node: Node): string {
  if (node.type === "text") return node.data;
  if ("name" in node && ["script", "style"].includes(node.name)) return "";
  if ("name" in node && node.name === "br") return "\n";
  const value = "children" in node ? node.children.map(text).join("") : "";
  return (
    value +
    ("name" in node && /^(p|div|h[1-6]|li|pre|blockquote)$/.test(node.name)
      ? "\n"
      : "")
  );
}
export function noteFields(fields: Fields): Fields {
  return Object.fromEntries(
    Object.entries(fields).filter(
      ([k, value]) =>
        k === "body" ||
        (k.startsWith(stepNotePrefix) &&
          typeof value === "string" &&
          !!value.trim()),
    ),
  );
}
// To Do can normalize an HTML body to text and CRLF. Compare visible content,
// while still checking every step's independent note value exactly.
export function comparableNoteFields(fields: Fields): Fields {
  const result = noteFields(fields);
  if (result.body)
    result.body = text(
      parseDocument(
        String((result.body as { content?: string }).content || ""),
      ),
    )
      .replaceAll("\r", "")
      .trim();
  return result;
}
export function withoutStepNotes(fields: Fields): Fields {
  return Object.fromEntries(
    Object.entries(fields).filter(([k]) => !k.startsWith(stepNotePrefix)),
  );
}
export function hasStepNotes(fields: Fields) {
  return Object.keys(fields).some((k) => k.startsWith(stepNotePrefix));
}
export function escapeNote(value: string) {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll("\n", "<br>");
}

// The myTodo note block uses native Microsoft checklistItem IDs to track reordered steps.
export function encodeStepNotes(
  body: string,
  notes: { id: string; title: string; content: string }[],
): string {
  if (!notes.length) return body;
  const sections = notes.map((note) => {
    if (/\[\/?myTodo-/.test(note.content))
      throw new Error("步骤备注包含保留标记 [myTodo-，请移除该标记后同步。");
    return `<p>[myTodo-Step:${encodeURIComponent(note.id)}]</p><p>步骤：${escapeNote(note.title.replace(/[\r\n]+/g, " "))}</p><p>${escapeNote(note.content.trim())}</p><p>[/myTodo-Step]</p>`;
  });
  const result = `${body ? sanitizeNote(body.startsWith("<") ? body : `<p>${escapeNote(body)}</p>`) : ""}<p>${stepNotesSeparator}</p><p>${header}</p>${sections.join("")}<p>${end}</p>`;
  if (result.length > 100000)
    throw new Error("任务总描述与步骤备注合计过长，请缩短后再同步。");
  return result;
}

export function decodeStepNotes(body: string): {
  body: string;
  notes: Record<string, string>;
} {
  const doc = parseDocument(body, {
    withStartIndices: true,
    withEndIndices: true,
  });
  const blocks: Node[] = [];
  function walk(node: Node) {
    if ("name" in node && /^(p|div|h[1-6]|pre)$/.test(node.name)) {
      const value = text(node).trim();
      if (value === stepNotesSeparator || value === header) {
        blocks.push(node);
        return;
      }
    }
    if ("children" in node) node.children.forEach(walk);
  }
  walk(doc);
  const start = blocks.findIndex(
    (node, index) =>
      text(node).trim() === stepNotesSeparator &&
      text(blocks[index + 1] || doc).trim() === header &&
      !text(
        parseDocument(
          body.slice(
            (node.endIndex ?? -1) + 1,
            blocks[index + 1]?.startIndex ?? 0,
          ),
        ),
      ).trim(),
  );
  if (start < 0) {
    const lines = text(doc).replaceAll("\r", "").split("\n");
    const index = lines.findIndex(
      (line, i) =>
        line.trim() === stepNotesSeparator &&
        lines
          .slice(i + 1)
          .find((next) => next.trim())
          ?.trim() === header,
    );
    if (index >= 0)
      return decodeStepNotes(
        `<p>${escapeNote(lines.slice(0, index).join("\n").trim())}</p>` +
          lines
            .slice(index)
            .map((line) => `<p>${escapeNote(line)}</p>`)
            .join(""),
      );
    if (text(doc).includes(header))
      throw new Error(
        "步骤备注区分隔符或标记已损坏；原文已保留，请检查描述中的 ------------步骤描述 与备注区标记。",
      );
    return { body, notes: {} };
  }
  const separator = blocks[start]!;
  const heading = blocks[start + 1]!;
  const tail = text(parseDocument(body.slice((heading.endIndex ?? -1) + 1)))
    .replaceAll("\r", "")
    .trim();
  const notes: Record<string, string> = Object.create(null);
  const lines = tail.split("\n");
  let current = "",
    content: string[] = [],
    ended = false;
  for (const line of lines) {
    const value = line.trim();
    if (ended && value)
      throw new Error("步骤备注区结尾之后存在未识别内容，请先核对原文。");
    const match = /^\[myTodo-Step:([^\]]+)\]$/.exec(value);
    if (!current && match) {
      current = decodeURIComponent(match[1]!);
      if (!current || current.length > 2000 || Object.hasOwn(notes, current))
        throw new Error("步骤备注关联 ID 无效或重复，已保留原文。");
      content = [];
    } else if (current && value === "[/myTodo-Step]") {
      let value = content.join("\n").trim();
      if (value.startsWith("步骤："))
        value = value.slice(value.indexOf("\n") + 1).trim();
      notes[current] = value;
      current = "";
    } else if (!current && value === end) ended = true;
    else if (current) content.push(line);
    else if (value)
      throw new Error("步骤备注区结构已变化，已保留原文，请先核对再同步。");
  }
  if (current || !ended)
    throw new Error("步骤备注区不完整，已保留原文，请先核对再同步。");
  return {
    body: sanitizeNote(body.slice(0, separator.startIndex ?? 0)),
    notes,
  };
}
