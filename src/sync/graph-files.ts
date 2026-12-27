import type { Attachment } from "../types/todo";
import type { Entity } from "./sync-engine";
import { createHash } from "./platform";
export function bytes(dataUrl: string) {
  const payload = dataUrl.split(",")[1];
  if (payload === undefined) throw new Error("附件内容不可用");
  return Uint8Array.from(atob(payload), (c) => c.charCodeAt(0));
}
export function localFileFields(file: Attachment) {
  const buffer = bytes(file.dataUrl);
  return {
    name: file.name,
    size: buffer.length,
    contentType: file.contentType || "application/octet-stream",
    contentHash: createHash("sha256").update(buffer).digest("hex"),
  };
}
export async function importGraphFile(
  path: string,
  metadata: any,
  request: (path: string) => Promise<any>,
  boundId?: string,
): Promise<Entity> {
  const detail =
    metadata.contentBytes !== undefined ? metadata : await request(path);
  if (typeof detail.contentBytes !== "string")
    throw new Error("微软附件读取不完整，已暂停同步");
  const dataUrl = "data:application/octet-stream;base64," + detail.contentBytes;
  return {
    id: path,
    localId: boundId || crypto.randomUUID(),
    parent: path.slice(0, path.lastIndexOf("/attachments/")),
    kind: "attachment",
    fields: localFileFields({ ...metadata, dataUrl }),
    raw: { ...metadata, contentBytes: undefined, dataUrl },
  };
}
