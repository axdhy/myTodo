import { invoke } from "@tauri-apps/api/core";
import type { Task, Workspace } from "../types/todo";
import { renewStepIds } from "../utils/steps.js";
import {
  stepNotePrefix,
  noteFields,
  comparableNoteFields,
  withoutStepNotes,
  hasStepNotes,
  encodeStepNotes,
  decodeStepNotes,
  escapeNote,
} from "./step-notes.js";
import { assertExtensionData, extensionPayload } from "../types/graph-data.js";
const extensionNamespace = "org.mytodo.local.v1";
import { bytes, localFileFields, importGraphFile } from "./graph-files";
import { request } from "./platform";
import isDeepStrictEqual from "fast-deep-equal";
import { createHash, randomUUID } from "./platform.js";
import {
  readMicrosoftOrganization,
  applyMicrosoftOrganization,
  localId as groupId,
} from "./microsoft-groups.js";
import {
  recoverGroupCreate,
  writeMicrosoftOrganization,
} from "./microsoft-group-write.js";
import { planMicrosoftDay, applyMicrosoftDay } from "./microsoft-day.js";
import { sanitizeNote } from "./notes.js";
import {
  synchronize,
  type Resolution,
  SyncConflict,
  type Entity,
  type Fields,
  type Remote,
  type SyncState,
} from "./sync-engine.js";
export const graphContracts: Record<string, string[]> = {
  list: [
    "id",
    "displayName",
    "isOwner",
    "isShared",
    "wellknownListName",
    "extensions",
    "singleValueExtendedProperties",
    "tasks",
  ],
  task: [
    "id",
    "title",
    "status",
    "importance",
    "body",
    "bodyLastModifiedDateTime",
    "categories",
    "completedDateTime",
    "createdDateTime",
    "dueDateTime",
    "hasAttachments",
    "lastModifiedDateTime",
    "recurrence",
    "reminderDateTime",
    "isReminderOn",
    "startDateTime",
    "attachments",
    "checklistItems",
    "linkedResources",
    "extensions",
    "singleValueExtendedProperties",
  ],
  step: [
    "id",
    "displayName",
    "isChecked",
    "createdDateTime",
    "checkedDateTime",
  ],
  attachment: [
    "id",
    "name",
    "size",
    "contentType",
    "contentBytes",
    "lastModifiedDateTime",
  ],
  resource: ["id", "applicationName", "displayName", "externalId", "webUrl"],
  extension: ["id", "extensionName"],
};
export class GraphError extends Error {
  diagnostic?: { code?: string; requestId?: string };
  get definitive() {
    return this.status >= 400 && this.status < 500;
  }
  constructor(public status: number) {
    super(
      status === 401
        ? "请重新登录并授权 Microsoft To Do 读写权限。"
        : status === 403
          ? "微软未允许此操作，请检查共享清单权限或重新授权。"
          : status === 429
            ? "Microsoft 请求频率受限，请稍后重试。"
            : `Microsoft To Do 请求失败 (${status})，可重试。`,
    );
  }
}
async function graphRead(url: URL, token: string) {
  const [status, body, retry] = await invoke<[number, string, string | null]>(
    "graph_read",
    { url: url.href, token },
  );
  return new Response(status === 204 || status === 304 ? null : body, {
    status,
    headers: retry ? { "retry-after": retry } : {},
  });
}
export class GraphClient {
  constructor(
    private token: string,
    private transport: typeof fetch = request,
  ) {}
  async request(
    path: string,
    method = "GET",
    body?: unknown,
    etag?: string,
    attempt = 0,
  ): Promise<any> {
    const url = new URL(path, "https://graph.microsoft.com/v1.0/");
    if (
      url.origin !== "https://graph.microsoft.com" ||
      !url.pathname.startsWith("/v1.0/me/todo/")
    )
      throw new Error("Invalid Graph URL");
    const response =
      method === "GET" && this.transport === request
        ? await graphRead(url, this.token)
        : await this.transport(url, {
            method,
            redirect: "error",
            signal: AbortSignal.timeout(30000),
            headers: {
              Authorization: `Bearer ${this.token}`,
              "Content-Type": "application/json",
              ...(etag ? { "If-Match": etag } : {}),
              Prefer: 'outlook.timezone="China Standard Time"',
            },
            ...(body === undefined ? {} : { body: JSON.stringify(body) }),
          });
    const rawBody = response.status === 204 ? "" : await response.text();
    let payload: any;
    try {
      payload = rawBody ? JSON.parse(rawBody) : undefined;
    } catch {
      payload = { rawText: rawBody };
    }
    if (
      method === "GET" &&
      [429, 503].includes(response.status) &&
      attempt < 2
    ) {
      const retry = response.headers.get("retry-after");
      const seconds = retry ? Number(retry) : 1;
      const delay = Number.isFinite(seconds)
        ? seconds * 1000
        : Math.max(0, Date.parse(retry!) - Date.now());
      if (delay <= 10000) {
        await new Promise((resolve) =>
          setTimeout(resolve, Math.max(250, delay)),
        );
        return this.request(path, method, body, etag, attempt + 1);
      }
    }
    if (method === "DELETE" && response.status === 404) return;
    if (!response.ok) {
      const error = new GraphError(response.status);
      error.diagnostic = {
        code: payload?.error?.code,
        requestId:
          response.headers.get("request-id") ||
          payload?.error?.innerError?.["request-id"],
      };
      if (response.status === 412)
        error.message =
          "微软端已在读取后发生变化，操作未执行，请重新拉取后重试。";
      throw error;
    }
    return payload;
  }
  async uploadAttachment(
    parent: string,
    bytes: Uint8Array,
    name: string,
    contentType: string,
  ) {
    if (bytes.length < 3 * 1024 * 1024)
      return this.request(parent + "/attachments", "POST", {
        "@odata.type": "#microsoft.graph.taskFileAttachment",
        name,
        contentType,
        contentBytes: await new Promise<string>((resolve, reject) => {
          const reader = new FileReader();
          reader.onload = () => resolve(String(reader.result).split(",")[1]!);
          reader.onerror = () => reject(reader.error);
          reader.readAsDataURL(new Blob([new Uint8Array(bytes)]));
        }),
      });
    if (bytes.length > 25 * 1024 * 1024)
      throw new Error("Attachment exceeds 25 MB");
    const session = await this.request(
      parent + "/attachments/createUploadSession",
      "POST",
      {
        attachmentInfo: {
          attachmentType: "file",
          name,
          size: bytes.length,
          contentType,
        },
      },
    );
    const url = new URL(session.uploadUrl);
    if (
      url.origin !== "https://graph.microsoft.com" ||
      !/^\/(v1\.0|beta)\/(me|users\/[^/]+)\/todo\//.test(url.pathname) ||
      !url.pathname.includes("/attachmentSessions/")
    )
      throw new Error("Untrusted attachment upload URL");
    url.pathname =
      url.pathname.replace(/\/content$/, " ").trimEnd() + "/content";
    let finalLocation: string | null = null;
    for (let offset = 0; offset < bytes.length; offset += 2 * 1024 * 1024) {
      const chunk = bytes.subarray(
        offset,
        Math.min(offset + 2 * 1024 * 1024, bytes.length),
      );
      const response = await this.transport(url, {
        method: "PUT",
        redirect: "error",
        signal: AbortSignal.timeout(60000),
        headers: {
          Authorization: `Bearer ${this.token}`,
          "Content-Type": "application/octet-stream",
          "Content-Length": String(chunk.length),
          "Content-Range": `bytes ${offset}-${offset + chunk.length - 1}/${bytes.length}`,
        },
        body: new Uint8Array(chunk),
      });
      const text = await response.text();
      let payload: any;
      try {
        payload = text ? JSON.parse(text) : null;
      } catch {
        payload = { rawText: text };
      }
      if (!response.ok) throw new GraphError(response.status);
      finalLocation = response.headers.get("location");
      if (offset + chunk.length === bytes.length) {
        if (payload?.id) return payload;
        if (finalLocation) {
          const location = new URL(finalLocation, url);
          return {
            id: decodeURIComponent(location.pathname.split("/").at(-1)!),
          };
        }
      }
    }
    throw new Error(
      "Upload completed without attachment identifier; reconcile before retry",
    );
  }
  async delta(path: string, state: SyncState): Promise<any[]> {
    state.delta ||= {};
    const previous = state.delta[path];
    let url = previous?.url || path + "/delta";
    let items = { ...previous?.items };
    const seen = new Set<string>();
    let restarted = false;
    for (;;) {
      if (seen.has(url)) throw new Error("Graph delta pagination loop");
      seen.add(url);
      let page;
      try {
        page = await this.request(url);
      } catch (e) {
        if (
          e instanceof GraphError &&
          e.status === 410 &&
          url !== path + "/delta" &&
          !restarted
        ) {
          restarted = true;
          seen.clear();
          url = path + "/delta";
          items = {};
          continue;
        }
        throw e;
      }
      if (!Array.isArray(page.value))
        throw new Error("Invalid Graph delta collection");
      for (const item of page.value) {
        if (typeof item?.id !== "string" || !item.id)
          throw new Error("Invalid Graph delta item");
        if (item["@removed"]) delete items[item.id];
        else items[item.id] = { ...items[item.id], ...item };
      }
      if (page["@odata.nextLink"]) {
        url = page["@odata.nextLink"];
        continue;
      }
      if (!page["@odata.deltaLink"])
        throw new Error("Missing Graph delta link");
      state.delta[path] = { url: page["@odata.deltaLink"], items };
      return Object.values(items);
    }
  }
  async openExtensions(path: string, resource: any, knownIds: string[] = []) {
    const known = [
      ...new Set([
        ...knownIds,
        ...(resource.extensions || []).map((x: any) => x.id),
      ]),
    ] as string[];
    // Personal To Do returns 404 for the navigation collection even though
    // resource expansion is accepted. Keep the actual expanded response.
    const expanded = await this.request(
      path +
        "?" +
        new URLSearchParams({
          $expand: `extensions($filter=id eq '${extensionNamespace}')`,
        }),
    );
    // A full GET is authoritative for omitted nullable fields. Merging a delta
    // object alone can otherwise resurrect a cleared due date or deleted steps.
    if (
      expanded.id &&
      (Object.hasOwn(expanded, "title") ||
        Object.hasOwn(expanded, "displayName"))
    ) {
      const kind = path.includes("/tasks/") ? "task" : "list";
      const unexpandedRelations = new Set([
        "attachments",
        "linkedResources",
        "singleValueExtendedProperties",
        "tasks",
      ]);
      for (const field of graphContracts[kind] || [])
        if (!unexpandedRelations.has(field) && !Object.hasOwn(expanded, field))
          delete resource[field];
      for (const key of Object.keys(resource))
        if (
          key.includes("@odata.") &&
          key !== "@odata.etag" &&
          !Object.hasOwn(expanded, key)
        )
          delete resource[key];
      Object.assign(resource, expanded);
    }
    if (Object.hasOwn(expanded, "extensions"))
      resource.extensions = expanded.extensions;
    const extensions = [...(resource.extensions || [])];
    for (const id of known) {
      if (
        id.endsWith(extensionNamespace) ||
        extensions.some((x) => x.id === id)
      )
        continue;
      try {
        extensions.push(
          await this.request(path + "/extensions/" + segment(id)),
        );
      } catch (e) {
        if (!(e instanceof GraphError && e.status === 404)) throw e;
      }
    }
    if (extensions.length || Object.hasOwn(expanded, "extensions"))
      resource.extensions = extensions;
  }
  async extendedProperties(
    path: string,
    resource: any,
    configuredIds: string[],
  ) {
    const properties = new Map(
      (resource.singleValueExtendedProperties || []).map((p: any) => [p.id, p]),
    );
    const ids = new Set([...configuredIds, ...properties.keys()] as string[]);
    for (const id of ids) {
      const query = new URLSearchParams({
        $expand: `singleValueExtendedProperties($filter=id eq '${id.replaceAll("'", "''")}')`,
      });
      const expanded = await this.request(path + "?" + query);
      for (const property of expanded.singleValueExtendedProperties || [])
        properties.set(property.id, property);
    }
    if (ids.size || resource.singleValueExtendedProperties)
      resource.singleValueExtendedProperties = [...properties.values()];
  }
  async collection(path: string) {
    const values: any[] = [];
    const seen = new Set<string>();
    while (path) {
      if (seen.has(path)) throw new Error("Graph pagination loop");
      seen.add(path);
      const page = await this.request(path);
      if (!Array.isArray(page.value))
        throw new Error("Invalid Graph collection");
      values.push(...page.value);
      path = page["@odata.nextLink"] || "";
    }
    return values;
  }
}
const root = "/v1.0/me/todo/lists";
const segment = (id: string) => encodeURIComponent(id);
const date = (value: string) =>
  value
    ? {
        dateTime:
          value.length === 10
            ? value + "T00:00:00"
            : /(?:Z|[+-]\d\d:\d\d)$/.test(value)
              ? new Date(new Date(value).getTime() + 8 * 3600000)
                  .toISOString()
                  .slice(0, 19)
              : value,
        timeZone: "China Standard Time",
      }
    : null;
const day = (value: any) => value?.dateTime?.slice(0, 10) || "";
const reminder = (value: any) => {
  if (!value?.dateTime) return "";
  if (["China Standard Time", "Asia/Shanghai"].includes(value.timeZone))
    return value.dateTime.slice(0, 16);
  if (
    ["UTC", "Etc/UTC", "GMT"].includes(value.timeZone) ||
    /Z$/.test(value.dateTime)
  ) {
    const timestamp = new Date(
      /Z$/.test(value.dateTime) ? value.dateTime : value.dateTime + "Z",
    );
    return new Date(timestamp.getTime() + 8 * 3600000)
      .toISOString()
      .slice(0, 16);
  }
  throw new SyncConflict(
    `提醒时区暂不支持：${value.timeZone}，请先在微软端设置为中国标准时间或 UTC。`,
  );
};
function recurrence(t: Task): any {
  if (!t.repeat) return null;
  const start = t.due || t.createdAt.slice(0, 10),
    d = new Date(start + "T12:00:00Z");
  const days = [
    "sunday",
    "monday",
    "tuesday",
    "wednesday",
    "thursday",
    "friday",
    "saturday",
  ];
  const unit = t.repeat === "custom" ? t.repeatUnit || "day" : t.repeat;
  const pattern: Fields = {
    type:
      (
        {
          day: "daily",
          week: "weekly",
          month: "absoluteMonthly",
          year: "absoluteYearly",
          monthly: "absoluteMonthly",
          yearly: "absoluteYearly",
          weekdays: "weekly",
        } as Record<string, string>
      )[unit] || unit,
    interval: t.repeat === "custom" ? t.repeatEvery || 1 : 1,
  };
  if (pattern.type === "weekly") {
    pattern.daysOfWeek =
      t.repeat === "weekdays" ? days.slice(1, 6) : [days[d.getUTCDay()]];
    pattern.firstDayOfWeek = "sunday";
  }
  if (["absoluteMonthly", "absoluteYearly"].includes(String(pattern.type)))
    pattern.dayOfMonth = d.getUTCDate();
  if (pattern.type === "absoluteYearly") pattern.month = d.getUTCMonth() + 1;
  return { pattern, range: { type: "noEnd", startDate: start } };
}
function repeat(r: any): Pick<Task, "repeat" | "repeatEvery" | "repeatUnit"> {
  if (!r) return { repeat: "" };
  const p = r.pattern;
  const unit = (
    {
      daily: "day",
      weekly: "week",
      absoluteMonthly: "month",
      absoluteYearly: "year",
    } as const
  )[p.type as "daily"];
  if (!unit) return { repeat: "" }; // raw recurrence remains in the baseline for lossless unrelated edits
  if (
    p.type === "weekly" &&
    p.interval === 1 &&
    p.daysOfWeek?.join(",") === "monday,tuesday,wednesday,thursday,friday"
  )
    return { repeat: "weekdays" };
  if (p.interval === 1)
    return {
      repeat: (
        {
          day: "daily",
          week: "weekly",
          month: "monthly",
          year: "yearly",
        } as const
      )[unit],
    };
  return { repeat: "custom", repeatEvery: p.interval, repeatUnit: unit };
}
function taskFields(t: Task, base?: Fields): Fields {
  const fields: Fields = {
    title: t.title,
    status:
      t.status && (t.status === "completed") === t.completed
        ? t.status
        : t.completed
          ? "completed"
          : "notStarted",
    importance:
      t.importance && (t.importance === "high") === t.important
        ? t.importance
        : t.important
          ? "high"
          : "normal",
    body: {
      contentType: "html",
      content: sanitizeNote(
        (Object.values(t.stepNotes || {}).some((value) => value.trim()) ||
          hasStepNotes(base || {})) &&
          !/^<(p|ul|ol|h[1-6]|blockquote|pre)[\s>]/i.test(t.note) &&
          t.note
          ? `<p>${escapeNote(t.note)}</p>`
          : t.note,
      ),
    },
    completedDateTime: t.completed ? date(t.completedAt || t.createdAt) : null,
    dueDateTime: date(t.due),
    startDateTime: date(t.start || ""),
    isReminderOn: !!t.reminder,
    reminderDateTime: date(t.reminder),
    categories: t.categories,
    recurrence: recurrence(t),
    singleValueExtendedProperties: t.singleValueProperties || [],
  };
  if (base) {
    if (t.completed === (base.status === "completed")) {
      if (!t.status) fields.status = base.status;
      if (
        !t.completedAt ||
        t.completedAt === (base.completedDateTime as any)?.dateTime
      )
        fields.completedDateTime = base.completedDateTime;
    }
    if (t.important === (base.importance === "high"))
      if (!t.importance) fields.importance = base.importance;
    if ((t.start || "") === reminder(base.startDateTime))
      fields.startDateTime = base.startDateTime;
    if (t.due === day(base.dueDateTime)) fields.dueDateTime = base.dueDateTime;
    if (
      t.reminder === (base.isReminderOn ? reminder(base.reminderDateTime) : "")
    ) {
      fields.reminderDateTime = base.reminderDateTime;
      fields.isReminderOn = base.isReminderOn;
    }
    if (
      JSON.stringify(repeat(base.recurrence)) ===
      JSON.stringify({
        repeat: t.repeat,
        ...(t.repeat === "custom"
          ? { repeatEvery: t.repeatEvery, repeatUnit: t.repeatUnit }
          : {}),
      })
    )
      fields.recurrence =
        t.recurrence === undefined ? base.recurrence : t.recurrence;
  }
  if (
    t.recurrence !== undefined &&
    !isDeepStrictEqual(t.recurrence, base?.recurrence)
  )
    fields.recurrence = t.recurrence;
  for (const [id, content] of Object.entries(t.stepNotes || {}))
    if (content.trim()) {
      const key =
        !t.steps.some((step) => step.id === id) &&
        !Object.hasOwn(base || {}, stepNotePrefix + id) &&
        !/^(remote:|orphan:)/.test(id)
          ? "orphan:" + id
          : id;
      fields[stepNotePrefix + key] = content.trim();
    }
  return fields;
}
export function cloudFields(
  t: any,
  stepIds = new Map<string, string>(),
): Fields {
  const content = sanitizeNote(
    t.body?.contentType?.toLowerCase() === "text"
      ? escapeHtml(t.body.content)
      : t.body?.content || "",
  );
  let decoded;
  try {
    decoded = decodeStepNotes(content);
  } catch (error) {
    throw new SyncConflict(
      error instanceof Error ? error.message : "步骤备注格式错误",
    );
  }
  return {
    ...Object.fromEntries(
      Object.entries(decoded.notes).map(([native, content]) => [
        stepNotePrefix +
          (stepIds.get(native) ||
            (native.startsWith("orphan:") ? native : "remote:" + native)),
        content,
      ]),
    ),
    title: t.title || "（无标题）",
    status: t.status || "notStarted",
    importance: t.importance || "normal",
    body: { contentType: "html", content: decoded.body },
    dueDateTime: t.dueDateTime || null,
    startDateTime: t.startDateTime || null,
    isReminderOn: !!t.isReminderOn,
    reminderDateTime: t.reminderDateTime || null,
    categories: t.categories || [],
    completedDateTime: t.completedDateTime || null,
    recurrence: t.recurrence || null,
    singleValueExtendedProperties: t.singleValueExtendedProperties || [],
  };
}
function escapeHtml(s: string) {
  return s
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll("\n", "<br>");
}
export function workspaceEntities(
  w: Workspace,
  state: SyncState,
  user?: string,
): Entity[] {
  const lists = w.lists.filter((l) => !l.owner);
  const tasks = w.tasks.filter((t) => lists.some((l) => l.id === t.listId));
  return [
    ...lists.map((l) => ({
      id: l.id,
      kind: "list" as const,
      parent: "",
      fields: { displayName: l.name },
    })),
    ...tasks.flatMap((t) => [
      {
        id: t.id,
        kind: "task" as const,
        parent: t.listId,
        fields: taskFields(t, state.bindings[t.id]?.base),
        raw: { createdDateTime: t.createdAt },
      },
      ...(user
        ? t.attachments.map((a) => ({
            id: a.id,
            kind: "attachment" as const,
            parent: t.id,
            fields: localFileFields(a),
            raw: { dataUrl: a.dataUrl },
          }))
        : []),
      ...(t.sources || []).map((r) => ({
        id: r.id,
        kind: "resource" as const,
        parent: t.id,
        fields: {
          applicationName: r.applicationName,
          displayName: r.displayName,
          externalId: r.externalId,
          webUrl: r.webUrl,
        },
      })),
      ...(t.extensions || []).map((x) => ({
        id: x.id,
        kind: "extension" as const,
        parent: t.id,
        fields: { extensionName: x.extensionName, ...x.data },
      })),
      ...t.steps.map((s) => ({
        id: s.id,
        kind: "step" as const,
        parent: t.id,
        fields: {
          displayName: s.title,
          isChecked: s.completed,
          createdDateTime:
            s.createdAt || state.bindings[s.id]?.base.createdDateTime || null,
          checkedDateTime:
            s.completed || s.completed === state.bindings[s.id]?.base.isChecked
              ? s.checkedAt ||
                state.bindings[s.id]?.base.checkedDateTime ||
                null
              : null,
        },
      })),
    ]),
  ];
}
export function applyEntities(w: Workspace, entities: Entity[]) {
  const oldTasks = new Map(w.tasks.map((t) => [t.id, t]));
  w.lists = [
    ...w.lists.filter((l) => l.owner),
    ...entities
      .filter((e) => e.kind === "list")
      .map((e, i) => ({
        ...(w.lists.find((l) => l.id === e.id) || {
          color: "#5d70ba",
          groupId: "",
          order: i,
        }),
        id: e.id,
        name: String(e.fields.displayName),
        isOwner: e.raw?.isOwner as boolean | undefined,
        isShared: e.raw?.isShared as boolean | undefined,
        wellknownListName: e.raw?.wellknownListName as string | undefined,
      })),
  ];
  w.tasks = [
    ...w.tasks.filter((t) => w.lists.some((l) => l.owner && l.id === t.listId)),
    ...entities
      .filter((e) => e.kind === "task")
      .map((e, i): Task => {
        const f = e.fields,
          old = oldTasks.get(e.id);
        return {
          myDay: "",
          assignee: "",
          order: i,
          ...old,
          createdAt: String(
            e.raw?.createdDateTime ||
              old?.createdAt ||
              new Date().toISOString(),
          ),
          attachments: entities
            .filter((x) => x.kind === "attachment" && x.parent === e.id)
            .map((x) => ({
              id: x.id,
              dataUrl: String(
                x.raw?.dataUrl ||
                  old?.attachments.find((a) => a.id === x.id)?.dataUrl ||
                  "",
              ),
              name: String(x.fields.name),
              size: Number(x.fields.size),
              contentType: String(x.fields.contentType),
              contentHash: String(x.fields.contentHash),
              lastModifiedAt: x.raw?.lastModifiedDateTime as string | undefined,
              remote: !!x.raw,
            })),
          id: e.id,
          listId: e.parent,
          title: String(f.title),
          status: f.status as Task["status"],
          importance: f.importance as Task["importance"],
          start: reminder(f.startDateTime),
          recurrence: f.recurrence as Task["recurrence"],
          lastModifiedAt: e.raw?.lastModifiedDateTime as string | undefined,
          bodyLastModifiedAt: e.raw?.bodyLastModifiedDateTime as
            string | undefined,
          hasAttachments: e.raw?.hasAttachments as boolean | undefined,
          completed: f.status === "completed",
          completedAt: (f.completedDateTime as any)?.dateTime || "",
          important: f.importance === "high",
          note: sanitizeNote((f.body as any)?.content || ""),
          stepNotes: Object.fromEntries(
            Object.entries(f)
              .filter(
                ([key, value]) =>
                  key.startsWith(stepNotePrefix) &&
                  typeof value === "string" &&
                  value,
              )
              .map(([key, value]) => [
                key.slice(stepNotePrefix.length),
                String(value),
              ]),
          ),
          due: day(f.dueDateTime),
          reminder: f.isReminderOn ? reminder(f.reminderDateTime) : "",
          repeatEvery: undefined,
          repeatUnit: undefined,
          ...repeat(f.recurrence),
          categories: f.categories as string[],
          sources: entities
            .filter((x) => x.kind === "resource" && x.parent === e.id)
            .map((x) => ({
              id: x.id,
              applicationName: String(x.fields.applicationName || ""),
              displayName: String(x.fields.displayName || ""),
              externalId: String(x.fields.externalId || ""),
              webUrl: String(x.fields.webUrl || ""),
            })),
          extensions: entities
            .filter((x) => x.kind === "extension" && x.parent === e.id)
            .map((x) => {
              const { extensionName, ...data } = x.fields;
              return { id: x.id, extensionName: String(extensionName), data };
            }),
          singleValueProperties: (f.singleValueExtendedProperties ||
            []) as Task["singleValueProperties"],
          steps: entities
            .filter((s) => s.kind === "step" && s.parent === e.id)
            .map((s) => ({
              id: s.id,
              title: String(s.fields.displayName),
              completed: !!s.fields.isChecked,
              createdAt: (s.fields.createdDateTime || undefined) as
                string | undefined,
              checkedAt: (s.fields.checkedDateTime || undefined) as
                string | undefined,
            })),
        };
      }),
  ];
}
type DetailStamp = { checked: number; signature: string };
type TaskCursor = NonNullable<SyncState["delta"]>[string] & {
  details?: Record<string, DetailStamp>;
};

// A cursor may be checkpointed before the last upload succeeds. Bind the
// cache to the complete family we actually read, never just the cursor URL.
function detailSignature(group: Entity[], propertyIds: string[]) {
  const rows = group
    .map(({ id, kind, parent, fields }) => [id, kind, parent, fields] as const)
    .sort(([a], [b]) => a.localeCompare(b));
  return createHash("sha256")
    .update(JSON.stringify([propertyIds, rows]))
    .digest("hex");
}

export function graphRemote(
  client: GraphClient,
  w: Workspace,
  propertyIds: string[] = [],
  user?: string,
  incremental = false,
  progress?: (text: string) => void,
): Remote {
  const etags = new Map<string, string>();
  const deferredBodies = new Map<
    string,
    { entity: Entity; expected: Fields }
  >();
  const initialTasks = new Map<string, Fields>();
  let activeState: SyncState = { bindings: {} };
  const oldStepIds = new Map<string, string>();
  function nativeIds() {
    const ids = new Map(oldStepIds);
    for (const [id, binding] of Object.entries(activeState.bindings))
      if (binding.kind === "step")
        ids.set(id, decodeURIComponent(binding.remote.split("/").at(-1)!));
    return ids;
  }
  function notePayload(entity: Entity, allowPending = false) {
    const ids = nativeIds();
    const task = w.tasks.find((t) => t.id === entity.id);
    return encodeStepNotes(
      String((entity.fields.body as any)?.content || ""),
      Object.entries(entity.fields)
        .filter(
          ([key, value]) =>
            key.startsWith(stepNotePrefix) &&
            typeof value === "string" &&
            value.trim(),
        )
        .map(([key, content]) => {
          const local = key.slice(stepNotePrefix.length);
          const native =
            ids.get(local) ||
            (local.startsWith("remote:") ? local.slice(7) : undefined);
          if (
            !native &&
            task?.steps.some((step) => step.id === local) &&
            !allowPending
          )
            throw new SyncConflict(
              "步骤尚未创建成功，备注已保留，待步骤同步后重试。",
            );
          return {
            id:
              native ||
              (local.startsWith("orphan:") ? local : "orphan:" + local),
            title:
              task?.steps.find((step) => step.id === local)?.title ||
              "未关联步骤",
            content: String(content),
          };
        }),
    );
  }
  function defer(entity: Entity, expected: Fields) {
    deferredBodies.set(entity.id, { entity, expected });
  }
  return {
    committedFields(entity, previous) {
      if (!deferredBodies.has(entity.id)) return entity.fields;
      return { ...withoutStepNotes(entity.fields), ...noteFields(previous) };
    },
    async flush(entities, state, checkpoint) {
      let writes = 0;
      for (const { entity, expected } of deferredBodies.values()) {
        if (!entities.some((e) => e.id === entity.id)) continue;
        const binding = state.bindings[entity.id];
        if (!binding)
          throw new SyncConflict("任务映射尚未保存，步骤备注已保留。");
        const ids = new Map(
          [...nativeIds()].map(([local, native]) => [native, local]),
        );
        const current = await client.request(binding.remote);
        const currentFields = cloudFields(current, ids);
        if (
          !isDeepStrictEqual(
            comparableNoteFields(currentFields),
            comparableNoteFields(expected),
          )
        )
          throw new SyncConflict(
            "同步期间微软任务描述发生变化，步骤备注已保留，请重新拉取并核对。",
          );
        const content = notePayload(entity);
        if (current.body?.content !== content) {
          await client.request(
            binding.remote,
            "PATCH",
            { body: { contentType: "html", content } },
            current["@odata.etag"],
          );
          writes++;
        }
        const verified = cloudFields(await client.request(binding.remote), ids);
        if (
          !isDeepStrictEqual(
            comparableNoteFields(verified),
            comparableNoteFields(entity.fields),
          )
        )
          throw new SyncConflict(
            "微软步骤备注回读核对未通过，本地备注已保留，请核对后重试。",
          );
        entity.fields.body = verified.body;
        binding.base = {
          ...withoutStepNotes(binding.base),
          ...noteFields(entity.fields),
        };
        await checkpoint();
      }
      deferredBodies.clear();
      return writes;
    },
    validate(entities) {
      for (const e of entities) {
        if (e.kind === "task" && hasStepNotes(e.fields)) {
          try {
            notePayload(e, true);
          } catch (error) {
            throw new SyncConflict(
              error instanceof Error ? error.message : "步骤备注校验失败",
            );
          }
        }
        if (
          e.kind === "extension" &&
          e.fields.extensionName === extensionNamespace
        ) {
          const { extensionName: _, ...data } = e.fields;
          assertExtensionData(data);
        }
        if (
          e.kind === "resource" &&
          e.fields.webUrl &&
          e.fields.webUrl !== e.raw?.webUrl
        ) {
          try {
            const url = new URL(String(e.fields.webUrl));
            if (!["http:", "https:"].includes(url.protocol)) throw new Error();
          } catch {
            throw new SyncConflict("来源链接仅支持有效的 http 或 https 地址。");
          }
        }
      }
    },
    async read(state) {
      activeState = state;
      const bindingIds = new Map(
        Object.entries(state.bindings).map(([id, b]) => [b.remote, id]),
      );
      const local = new Map(
        (incremental ? workspaceEntities(w, state, user) : []).map((e) => [
          e.id,
          e,
        ]),
      );
      const families = new Map<string, Entity[]>();
      const dirty = new Set<string>();
      for (const e of local.values()) {
        if (e.kind === "list") continue;
        const task = e.kind === "task" ? e.id : e.parent;
        const b = state.bindings[e.id];
        // Never authorize a write (including a child removal) from cache.
        if (
          !b?.raw ||
          b.kind !== e.kind ||
          b.parent !== e.parent ||
          !isDeepStrictEqual(e.fields, b.base)
        ) {
          dirty.add(task);
          continue;
        }
        const group = families.get(task) || [];
        group.push({
          id: b.remote,
          parent: state.bindings[b.parent]?.remote || "",
          kind: b.kind,
          raw: b.raw,
          fields: b.base,
        });
        families.set(task, group);
      }
      for (const [id, b] of Object.entries(state.bindings)) {
        if (!local.has(id)) dirty.add(b.kind === "task" ? id : b.parent);
      }
      for (const [id, binding] of Object.entries(state.bindings))
        if (binding.kind === "step")
          oldStepIds.set(
            id,
            decodeURIComponent(binding.remote.split("/").at(-1)!),
          );
      const entities: Entity[] = [];
      // Refresh list membership authoritatively: a cached list delta can retain
      // an inaccessible/deleted list and abort every subsequent synchronization.
      // Task deltas remain incremental within the currently returned lists.
      progress?.("正在读取微软清单…");
      const lists = await client.collection(root);
      for (const [index, l] of lists.entries()) {
        const label = "清单 " + (index + 1) + "/" + lists.length;
        progress?.(label + " · 正在读取任务…");
        const listPath = root + "/" + segment(l.id);
        if (
          l.wellknownListName === "defaultList" &&
          !Object.values(state.bindings).some((b) => b.remote === listPath)
        )
          state.bindings.inbox = {
            remote: listPath,
            kind: "list",
            parent: "",
            base: { displayName: w.lists.find((l) => l.id === "inbox")!.name },
          };
        await client.openExtensions(listPath, l);
        await client.extendedProperties(listPath, l, propertyIds);
        entities.push({
          id: listPath,
          kind: "list",
          parent: "",
          raw: l,
          fields: { displayName: l.displayName },
        });
        const taskPath = listPath + "/tasks";
        const cursor: TaskCursor | undefined = state.delta?.[taskPath];
        // A just-created task can have a binding but not yet be present in
        // the old delta snapshot. Rebuild membership before inferring deletes.
        const absent = Object.values(state.bindings)
          .filter(
            (b) => b.kind === "task" && b.remote.startsWith(taskPath + "/"),
          )
          .map((b) => decodeURIComponent(b.remote.slice(taskPath.length + 1)))
          .filter((id) => !Object.hasOwn(cursor?.items ?? {}, id));
        const previous = absent.length ? undefined : cursor;
        const source: SyncState =
          cursor && !previous ? { bindings: state.bindings, delta: {} } : state;
        const tasks = await client.delta(taskPath, source);
        const next = source.delta![taskPath] as TaskCursor;
        if (
          incremental &&
          absent.some((id) => !Object.hasOwn(next.items, id))
        ) {
          throw new SyncConflict(
            "微软尚未返回已绑定的任务，请手动拉取并核对，暂不自动删除。",
          );
        }
        const details: Record<string, DetailStamp> = Object.create(null);
        const batchSize = 4;
        const report = (count: number) =>
          progress?.(label + " · 任务 " + count + "/" + tasks.length);
        report(0);
        for (let offset = 0; offset < tasks.length; offset += batchSize) {
          const groups = await Promise.all(
            tasks.slice(offset, offset + batchSize).map(async (t) => {
              const path = listPath + "/tasks/" + segment(t.id);
              const stamp = previous?.details?.[t.id];
              const localId = bindingIds.get(path);
              const cached =
                localId && !dirty.has(localId) && families.get(localId);
              // delta replaces every reported item (including identical
              // sparse updates), retaining references only for untouched IDs.
              // Periodically refresh children that may not bump a task delta.
              if (
                incremental &&
                cached &&
                stamp &&
                previous?.items[t.id] === t &&
                stamp.checked <= Date.now() &&
                Date.now() - stamp.checked < 30 * 60_000 &&
                detailSignature(cached, propertyIds) === stamp.signature
              ) {
                details[t.id] = stamp;
                initialTasks.set(
                  path,
                  cached.find((e) => e.kind === "task")!.fields,
                );
                return cached;
              }
              await client.openExtensions(
                path,
                t,
                Object.values(state.bindings)
                  .filter(
                    (b) =>
                      b.kind === "extension" &&
                      b.remote.startsWith(path + "/extensions/"),
                  )
                  .map((b) => decodeURIComponent(b.remote.split("/").at(-1)!)),
              );
              await client.extendedProperties(path, t, propertyIds);
              t.attachments =
                t.hasAttachments === false
                  ? []
                  : await client.collection(path + "/attachments");
              const fileEntities: Entity[] = [];
              for (const attachment of t.attachments) {
                const filePath =
                  path + "/attachments/" + segment(attachment.id);
                if (user) {
                  const binding = Object.entries(state.bindings).find(
                    ([, b]) => b.remote === filePath,
                  );
                  fileEntities.push(
                    await importGraphFile(
                      filePath,
                      attachment,
                      (p) => client.request(p),
                      binding?.[0],
                    ),
                  );
                  continue;
                }
                const detail = await client.request(
                  path + "/attachments/" + segment(attachment.id),
                );
                const { contentBytes: _content, ...metadata } = detail;
                Object.assign(attachment, metadata);
              }
              t.linkedResources = await client.collection(
                path + "/linkedResources",
              );
              let steps: any[];
              if (Array.isArray(t.checklistItems)) {
                steps = [...t.checklistItems];
                if (t["checklistItems@odata.nextLink"])
                  steps.push(
                    ...(await client.collection(
                      t["checklistItems@odata.nextLink"],
                    )),
                  );
              } else steps = await client.collection(path + "/checklistItems");
              const stepIds = new Map<string, string>();
              for (const step of steps) {
                const remote = path + "/checklistItems/" + segment(step.id);
                const existing = Object.entries(state.bindings).find(
                  ([, binding]) => binding.remote === remote,
                );
                stepIds.set(step.id, existing?.[0] || randomUUID());
              }
              const incomingFields = cloudFields(t, stepIds);
              initialTasks.set(path, incomingFields);
              const group: Entity[] = [
                ...fileEntities,
                ...t.linkedResources.map((r: any): Entity => ({
                  id: path + "/linkedResources/" + segment(r.id),
                  kind: "resource",
                  parent: path,
                  raw: r,
                  fields: {
                    applicationName: r.applicationName || "",
                    displayName: r.displayName || "",
                    externalId: r.externalId || "",
                    webUrl: r.webUrl || "",
                  },
                })),
                ...(t.extensions || []).map((x: any): Entity => {
                  const { id, extensionName, ...rest } = x;
                  const data = Object.fromEntries(
                    Object.entries(rest).filter(
                      ([k]) => !k.startsWith("@") && !k.includes("@odata."),
                    ),
                  );
                  return {
                    id: path + "/extensions/" + segment(id),
                    kind: "extension",
                    parent: path,
                    raw: x,
                    fields: { extensionName: extensionName || id, ...data },
                  };
                }),
                {
                  id: path,
                  kind: "task",
                  parent: listPath,
                  raw: t,
                  fields: incomingFields,
                },
              ];
              for (const step of steps)
                group.push({
                  id: path + "/checklistItems/" + segment(step.id),
                  localId: stepIds.get(step.id),
                  kind: "step",
                  parent: path,
                  raw: step,
                  fields: {
                    displayName: step.displayName,
                    isChecked: !!step.isChecked,
                    createdDateTime: step.createdDateTime || null,
                    checkedDateTime: step.checkedDateTime || null,
                  },
                });
              details[t.id] = {
                checked: Date.now(),
                signature: detailSignature(group, propertyIds),
              };
              return group;
            }),
          );
          entities.push(...groups.flat());
          report(offset + groups.length);
        }
        next.details = details;
        state.delta![taskPath] = next;
      }
      for (const e of entities)
        if (e.raw?.["@odata.etag"])
          etags.set(e.id, String(e.raw["@odata.etag"]));
      return entities;
    },
    async create(e, parent) {
      if (e.kind === "task" && hasStepNotes(e.fields))
        defer(e, withoutStepNotes(e.fields));
      if (e.kind === "attachment") {
        if (!user) throw new Error("Attachment account missing");
        const result = await client.uploadAttachment(
          parent,
          bytes(String(e.raw?.dataUrl)),
          String(e.fields.name),
          String(e.fields.contentType),
        );
        return parent + "/attachments/" + segment(result.id);
      }
      const path =
        e.kind === "list"
          ? root
          : parent +
            {
              task: "/tasks",
              step: "/checklistItems",
              resource: "/linkedResources",
              extension: "/extensions",
            }[e.kind as "task"];
      const result = await client.request(
        path,
        "POST",
        e.kind === "extension"
          ? {
              "@odata.type": "microsoft.graph.openTypeExtension",
              ...extensionPayload(e.fields),
            }
          : e.kind === "task"
            ? {
                ...withoutStepNotes(e.fields),
                createdDateTime: e.raw?.createdDateTime,
              }
            : e.fields,
      );
      if (!result?.id) throw new Error("Missing Graph identifier");
      return path + "/" + segment(result.id);
    },
    async update(_e, path, _parent, patch) {
      if (
        _e.kind === "task" &&
        (hasStepNotes(_e.fields) || hasStepNotes(initialTasks.get(path) || {}))
      ) {
        defer(_e, initialTasks.get(path) || {});
        patch = Object.fromEntries(
          Object.entries(patch).filter(
            ([key]) => key !== "body" && !key.startsWith(stepNotePrefix),
          ),
        );
        if (!Object.keys(patch).length) return false;
      }
      if (_e.kind === "attachment")
        throw new SyncConflict(
          "附件内容或名称不能原地修改，请移除后添加新文件。",
        );
      const patchBody = Object.fromEntries(
        Object.entries(patch).map(([key, value]) => [
          key,
          value === undefined ? null : value,
        ]),
      );
      const body =
        _e.kind === "extension" ? extensionPayload(patchBody) : patchBody;
      for (const [key, value] of Object.entries(patchBody))
        _e.fields[key] = value;
      const updated = await client.request(
        path,
        "PATCH",
        body,
        _e.raw?.["@odata.etag"] as string | undefined,
      );
      if (updated?.id && _e.raw) Object.assign(_e.raw, updated);
    },
    async remove(_kind, path) {
      await client.request(path, "DELETE", undefined, etags.get(path));
    },
  };
}
export function prepareTaskMoves(workspace: Workspace, state: SyncState) {
  let moved = false;
  for (const t of workspace.tasks) {
    const b = state.bindings[t.id];
    if (b?.kind !== "task" || b.parent === t.listId) continue;
    const source = workspace.lists.find((l) => l.id === b.parent),
      target = workspace.lists.find((l) => l.id === t.listId);
    if (
      !target ||
      source?.owner ||
      target.owner ||
      target.wellknownListName === "flaggedEmails"
    )
      throw new SyncConflict("此清单不支持跨清单迁移。");
    t.id = randomUUID();
    renewStepIds(t, randomUUID);
    t.sources = t.sources?.map((r) => ({ ...r, id: randomUUID() }));
    t.extensions = t.extensions?.map((x) => ({ ...x, id: randomUUID() }));
    t.attachments = t.attachments.map((a) => ({
      ...a,
      id: randomUUID(),
      remote: false,
    }));
    moved = true;
  }

  return moved;
}

export async function syncMicrosoft(
  workspace: Workspace,
  state: SyncState,
  user: string,
  token: string,
  mode: "pull" | "upload",
  checkpoint: () => Promise<void>,
  validateLocal: () => void,
  choices: Resolution = {},
  organizationToken?: string,
  automatic = false,
  progress?: (text: string) => void,
) {
  if (!user.startsWith("microsoft:"))
    throw new SyncConflict("永久离线数据不能同步到微软。");
  if (mode === "upload" && (!state.bindings.inbox || !state.lastSync))
    throw new SyncConflict("请先从微软完整读取任务。");
  if (!workspace.lists.some((l) => l.id === "inbox"))
    throw new SyncConflict("本机缺少默认列表，已暂停同步。");
  const original = structuredClone(workspace);
  const inbox = state.bindings.inbox?.remote;

  let pendingGroups = 0;
  progress?.("正在读取分组和我的一天…");
  const organization = organizationToken
    ? await readMicrosoftOrganization(organizationToken, request).catch(
        () => undefined,
      )
    : undefined;
  if (organization && state.groupCreate)
    recoverGroupCreate(workspace, state, organization);
  if (organization)
    applyMicrosoftOrganization(
      workspace,
      state,
      organization,
      original,
      choices,
      true,
    );
  const day =
    organizationToken && organization
      ? await planMicrosoftDay(
          workspace,
          state,
          organizationToken,
          choices,
          request,
        )
      : undefined;
  const beforeMove = new Map(workspace.tasks.map((t) => [t.id, t]));

  if (mode === "upload") prepareTaskMoves(workspace, state);
  const remote = graphRemote(
    new GraphClient(token, request),
    workspace,
    [],
    user,
    automatic,
    progress,
  );
  const local = workspaceEntities(workspace, state, user);
  const readGraph = remote.read;
  remote.read = async (sync) => {
    const incoming = await readGraph(sync);
    progress?.("正在核对本机与微软任务…");
    if (
      !incoming.some(
        (row) =>
          row.kind === "list" &&
          row.id === sync.bindings.inbox?.remote &&
          row.raw?.wellknownListName === "defaultList",
      )
    )
      throw new SyncConflict("微软未返回默认清单，已停止同步。");
    const localRows = new Map(local.map((e) => [e.id, e]));
    const cloudRows = new Map(incoming.map((e) => [e.id, e]));
    for (const [id, b] of Object.entries(state.bindings)) {
      const left = localRows.get(id),
        right = cloudRows.get(b.remote);
      if (
        b.kind === "task" &&
        beforeMove.has(id) &&
        beforeMove.get(id)!.id !== id &&
        (!right || !isDeepStrictEqual(right.fields, b.base))
      )
        throw new SyncConflict(
          "移动前的任务已在微软修改或删除，请先核对两端内容。",
        );
      if (!!left === !!right) continue;
      const survivor = (left || right)!;
      if (b.kind === "task" && day) {
        const prior = state.myDay?.[id],
          task = beforeMove.get(id);
        const value =
          left && task
            ? { day: task.myDay, postponed: task.myDayPostponed || "" }
            : day.items.get(b.remote);
        if (right && prior && !value)
          throw new SyncConflict(
            "无法确认微软端的“我的一天”状态，已暂停删除。",
          );
        if (
          value &&
          (value.day !== (prior?.day || "") ||
            value.postponed !== (prior?.postponed || ""))
        )
          survivor.deleteReview = {
            加入我的一天: value.day,
            从我的一天移除: value.postponed,
          };
        if (
          task &&
          task.id !== id &&
          (!right ||
            !isDeepStrictEqual(right.fields, b.base) ||
            survivor.deleteReview)
        )
          throw new SyncConflict(
            "跨列表移动时原任务已被修改或删除，请先核对两端内容。",
          );
      }
      if (b.kind === "list" && organization) {
        const previous = state.organization?.folders.find((l) => l.id === id);
        const folder = organization.folders.find(
          (f) => f.Id === decodeURIComponent(b.remote.split("/").at(-1)!),
        );
        const current = left
          ? original.lists.find((l) => l.id === id)?.groupId
          : folder?.ParentFolderGroupId
            ? groupId(folder.ParentFolderGroupId)
            : "";
        if (previous && current !== undefined && current !== previous.groupId)
          survivor.deleteReview = {
            列表分组:
              workspace.groups.find((g) => g.id === current)?.name || "无分组",
          };
      }
    }
    return incoming;
  };
  const validate = remote.validate;
  remote.validate = (items) => {
    if (inbox && state.bindings.inbox?.remote !== inbox)
      throw new SyncConflict("微软默认清单标识发生变化，请先确认登录账号。");

    validateLocal();
    if (!items.some((item) => item.kind === "list" && item.id === "inbox"))
      throw new SyncConflict("默认清单不能删除。");
    validate?.(items);
  };
  const result = await synchronize(
    local,
    state,
    remote,
    mode,
    async (entities, next, final) => {
      if (!entities.some((e) => e.kind === "list" && e.id === "inbox"))
        throw new SyncConflict("默认清单不能删除。");
      applyEntities(workspace, entities);
      if (organization && final)
        pendingGroups = applyMicrosoftOrganization(
          workspace,
          next,
          organization,
          original,
          choices,
        ).pending;
      await checkpoint();
    },
    choices,
  );
  if (day) {
    let restoredAny = false;
    for (const task of workspace.tasks) {
      if (beforeMove.has(task.id)) continue;
      const b = state.bindings[task.id];
      if (!b || !state.myDay?.[task.id]) continue;
      const restored = day.items.get(b.remote);
      if (restored) {
        task.myDay = restored.day;
        task.myDayPostponed = restored.postponed;
        restoredAny = true;
      }
    }
    if (restoredAny) await checkpoint();
  }
  const days = day
    ? await applyMicrosoftDay(
        day,
        workspace,
        state,
        mode === "upload",
        checkpoint,
      )
    : { writes: 0, pending: 0 };
  let groupWrites = 0;
  if (organization && organizationToken && mode === "upload" && pendingGroups) {
    const outcome = await writeMicrosoftOrganization(
      workspace,
      state,
      organization,
      organizationToken,
      checkpoint,
      request,
    );
    groupWrites = outcome.writes;
    pendingGroups = outcome.pending;
  }
  return {
    writes: result.writes + days.writes + groupWrites,
    organizationAvailable: !!organization && !!day,
    pendingDay: days.pending,
    lastSync: result.state.lastSync,
    pendingGroups,
  };
}
