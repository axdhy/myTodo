import { stepNotePrefix, withoutStepNotes } from "./step-notes.js";
import isDeepStrictEqual from "fast-deep-equal";
import { createHash, randomUUID } from "./platform.js";

export type Fields = Record<string, unknown>;
export interface Entity {
  // Auxiliary changes participate in delete review but are not Graph fields.
  deleteReview?: Record<string, unknown>;
  id: string;
  kind: "list" | "task" | "step" | "attachment" | "resource" | "extension";
  localId?: string;
  parent: string;
  fields: Fields;
  raw?: Record<string, unknown>;
}
export interface Binding {
  raw?: Record<string, unknown>;
  remote: string;
  base: Fields;
  parent: string;
  kind: Entity["kind"];
}
interface PendingCreate {
  id: string;
  kind: Entity["kind"];
  parent: string;
  fields: Fields;
  attempt: string;
}
export interface CreateReview {
  title: string;
  parent: string;
  kind: Entity["kind"];
  retryKey: string;
  candidates: {
    key: string;
    title: string;
    created: string;
    reference: string;
  }[];
}
export interface SyncState {
  automatic?: boolean;
  layoutCheck?: {
    at: number;
    signature: string;
    available: boolean;
    pending: number;
  };
  dayCheck?: number;
  detailCheck?: number;
  myDay?: Record<string, { remote: string; day: string; postponed?: string }>;
  groupCreate?: { id: string; name: string; order: string; remote?: string };
  bindings: Record<string, Binding>;
  organization?: {
    groups: { id: string; name: string }[];
    folders: { id: string; groupId: string; order: number }[];
  };
  pending?: PendingCreate;
  unconfirmed?: PendingCreate[];
  lastSync?: string;
  delta?: Record<string, { url: string; items: Record<string, any> }>;
}
export interface Remote {
  read(state: SyncState): Promise<Entity[]>;
  create(entity: Entity, parent: string): Promise<string>;
  update(
    entity: Entity,
    remote: string,
    parent: string,
    patch: Fields,
  ): Promise<void | false>;
  remove(kind: Entity["kind"], remote: string, parent: string): Promise<void>;
  validate?(entities: Entity[]): void;
  // Adapters may defer compound-resource writes until child IDs are available.
  committedFields?(entity: Entity, previous: Fields): Fields;
  flush?(
    entities: Entity[],
    state: SyncState,
    checkpoint: () => Promise<void> | void,
  ): Promise<number>;
}
export class SyncConflict extends Error {}
export type Resolution = Record<string, "local" | "remote">;
export class FieldConflict extends SyncConflict {
  constructor(
    message: string,
    readonly detail: {
      key: string;
      field: string;
      local: unknown;
      remote: unknown;
    },
  ) {
    super(message);
  }
}
const equal = isDeepStrictEqual;
export function mergeFields(
  base: Fields,
  local: Fields,
  remote: Fields,
): Fields {
  const result = { ...remote };
  for (const key of new Set([
    ...Object.keys(base),
    ...Object.keys(local),
    ...Object.keys(remote),
  ])) {
    if (equal(local[key], base[key])) continue;
    if (!equal(remote[key], base[key]) && !equal(local[key], remote[key]))
      throw new SyncConflict(
        `同一字段在两端发生修改：${key.startsWith(stepNotePrefix) ? "步骤备注" : key}`,
      );
    result[key] = local[key];
  }
  return result;
}

// Treat a removed list/task and everything beneath it as one review unit.
// A row-by-row decision can otherwise resurrect orphaned steps or silently
// remove a new task when Graph cascades a parent DELETE.
function deletionPlans(
  local: Map<string, Entity>,
  cloud: Map<string, Entity>,
  remoteIds: Map<string, string>,
  bindings: SyncState["bindings"],
  mode: "upload" | "pull",
  choices: Resolution,
) {
  const children = new Map<string, Set<string>>();
  const link = (id: string, parent: string) => {
    if (!parent) return;
    if (!children.has(parent)) children.set(parent, new Set());
    children.get(parent)!.add(id);
  };
  const rows = Object.entries(bindings).sort(
    ([, a], [, b]) => rank(a.kind) - rank(b.kind),
  );
  for (const [id, b] of rows) {
    link(id, b.parent);
    if (b.kind !== "list" || (local.has(id) && cloud.has(id))) continue;
    const raw = cloud.has(id) ? cloud.get(id)?.raw : b.raw;
    if (
      id === "inbox" ||
      [b.raw, raw].some(
        (v) => v?.wellknownListName && v.wellknownListName !== "none",
      )
    )
      throw new SyncConflict("Microsoft 内置清单不能删除。");
    if (
      (cloud.has(id) || local.has(id)) &&
      (raw?.isOwner !== true || raw.wellknownListName !== "none")
    )
      throw new SyncConflict("无法确认微软清单类型或所有权，暂不删除清单。");
  }
  for (const side of [local, cloud]) {
    for (const e of side.values()) {
      const b = bindings[e.id];
      if (b && (e.kind !== b.kind || e.parent !== b.parent))
        throw new SyncConflict(
          "清单或任务归属已变化，请先核对两端的移动操作。",
        );
      if (
        e.kind === "list"
          ? !!e.parent
          : !e.parent ||
            side.get(e.parent)?.kind !== (e.kind === "task" ? "list" : "task")
      )
        throw new SyncConflict("同步数据缺少父级或层级异常，暂不执行删除。");
      link(e.id, e.parent);
    }
  }
  const covered = new Set<string>();
  const restore = new Set<string>();
  const remove = new Map<string, Set<string>>();
  for (const [root, binding] of rows) {
    if (covered.has(root) || (local.has(root) && cloud.has(root))) continue;
    const tree = new Set([root]);
    for (const id of tree) {
      covered.add(id);
      for (const child of children.get(id) ?? []) tree.add(child);
    }
    const side = local.has(root) ? local : cloud;
    const survivor = side.get(root);
    const remaining = [...tree].flatMap((id) => side.get(id) ?? []);
    if (
      survivor &&
      remaining.some(
        (e) =>
          e.deleteReview ||
          !bindings[e.id] ||
          !equal(e.fields, bindings[e.id]!.base),
      )
    ) {
      // Remote-only children receive a new local UUID on every preview.
      // Use their native IDs so a retry can recognise the reviewed version.
      const stable = (id: string) =>
        (side === cloud ? remoteIds.get(id) : id) ?? id;
      const snapshot = remaining
        .map((e) => {
          const fields = Object.fromEntries(
            Object.entries(e.fields).map(([k, v]) => [
              k.startsWith(stepNotePrefix)
                ? stepNotePrefix + stable(k.slice(stepNotePrefix.length))
                : k,
              v,
            ]),
          );
          return {
            id: stable(e.id),
            parent: stable(e.parent),
            kind: e.kind,
            fields,
            auxiliary: e.deleteReview,
            etag: e.raw?.["@odata.etag"],
          };
        })
        .sort((a, b) => a.id.localeCompare(b.id));
      const key = createHash("sha256")
        .update(
          JSON.stringify([
            "delete-tree",
            root,
            binding.remote,
            side === local ? "local" : "remote",
            snapshot,
          ]),
        )
        .digest("hex");
      const title =
        survivor.fields.title ||
        survivor.fields.displayName ||
        survivor.fields.name ||
        survivor.kind;
      const preview =
        remaining.length === 1
          ? { ...survivor.fields, ...survivor.deleteReview }
          : {
              内容: { ...survivor.fields, ...survivor.deleteReview },
              子项: remaining.slice(1).map((e) => ({
                类型: e.kind,
                内容: { ...e.fields, ...e.deleteReview },
              })),
            };
      if (
        !["local", "remote"].includes(choices[key] ?? "") ||
        mode !== "upload"
      )
        throw new FieldConflict(
          `${title}：一端删除、另一端修改。选择已删除的一端会删除此项及其 ${remaining.length - 1} 个子项。`,
          {
            key,
            field: "删除冲突",
            local: side === local ? preview : "已删除",
            remote: side === cloud ? preview : "已删除",
          },
        );
      if (choices[key] === (side === local ? "local" : "remote")) {
        if (
          side === local &&
          binding.kind === "list" &&
          (binding.raw?.isOwner !== true ||
            binding.raw.wellknownListName !== "none" ||
            binding.raw.isShared)
        )
          throw new SyncConflict(
            "无法安全重建已删除或失去访问权限的微软清单，请在微软端核对共享状态。",
          );
        for (const id of tree) restore.add(id);
        continue;
      }
    }
    remove.set(root, tree);
  }
  return { covered, restore, remove };
}
function label(fields: Fields) {
  return String(
    fields.title ||
      fields.displayName ||
      fields.name ||
      fields.extensionName ||
      "未命名",
  );
}

// A POST may have succeeded even if its reply never arrived. Only an explicit
// choice against the same fresh snapshot may link it or authorize another POST.
function reconcileCreates(
  local: Map<string, Entity>,
  incoming: Entity[],
  state: SyncState,
  choices: Resolution,
  mode: "pull" | "upload",
) {
  const queue = [...(state.unconfirmed ?? [])];
  if (state.pending) queue.push(state.pending);
  const reviews: CreateReview[] = [];
  const held = new Set<string>();
  const hidden = new Set<string>();
  if (!queue.length) return { cloud: incoming, held, reviews };
  const bound = new Set(Object.values(state.bindings).map((b) => b.remote));
  const remaining: PendingCreate[] = [];
  // Graph assigns temporary local step IDs on each read until binding.
  const nativeSteps = new Map(
    incoming
      .filter((e) => e.kind === "step" && e.localId)
      .map((e) => [e.localId, e.id]),
  );
  const fingerprint = (e: Entity) => [
    e.id,
    Object.entries(e.fields)
      .map(([field, value]) => [
        field.startsWith(stepNotePrefix)
          ? (nativeSteps.get(field.slice(stepNotePrefix.length)) ?? field)
          : field,
        value,
      ])
      .sort(([a], [b]) => String(a).localeCompare(String(b))),
    e.raw?.["@odata.etag"],
  ];
  for (const attempt of queue) {
    const row = local.get(attempt.id);
    // A discarded draft must never delete an unconfirmed cloud copy.
    if (!row) continue;
    if (row.kind !== attempt.kind || state.bindings[row.id])
      throw new SyncConflict("待核对的创建记录与本机数据不一致。");
    const parent = attempt.parent ? state.bindings[attempt.parent]?.remote : "";
    const possible = incoming
      .filter(
        (e) =>
          e.kind === row.kind &&
          e.parent === parent &&
          !bound.has(e.id) &&
          (e.kind !== "list" ||
            (e.raw?.isOwner !== false &&
              (!e.raw?.wellknownListName ||
                e.raw.wellknownListName === "none"))) &&
          (e.kind !== "attachment" || equal(row.fields, e.fields)),
      )
      .sort((a, b) => a.id.localeCompare(b.id));
    const key = createHash("sha256")
      .update(
        JSON.stringify([
          "create",
          attempt,
          row.parent,
          row.fields,
          possible.map(fingerprint),
        ]),
      )
      .digest("hex");
    const candidates = possible.map((e, i) => ({
      key: key + "-" + i,
      title: label(e.fields),
      created: String(e.raw?.createdDateTime || e.fields.createdDateTime || ""),
      reference: e.id.split("/").at(-1)!.slice(-10),
    }));
    const link = candidates.findIndex((c) => choices[c.key] === "remote");
    if (mode === "upload" && link >= 0 && row.parent === attempt.parent) {
      const match = possible[link]!;
      state.bindings[row.id] = {
        remote: match.id,
        parent: row.parent,
        kind: row.kind,
        base: attempt.fields ?? {},
        raw: match.raw,
      };
      bound.add(match.id);
      hidden.delete(match.id);
      continue;
    }
    if (mode === "upload" && choices[key] === "local") continue;
    remaining.push(attempt);
    held.add(row.id);
    for (const e of possible) hidden.add(e.id);
    reviews.push({
      title: label(row.fields),
      kind: row.kind,
      parent: label(local.get(row.parent)?.fields ?? { displayName: "清单" }),
      retryKey: key,
      candidates: row.parent === attempt.parent ? candidates : [],
    });
  }
  delete state.pending;
  if (remaining.length) state.unconfirmed = remaining;
  else delete state.unconfirmed;
  // Lists, tasks and their children may arrive in any order.
  for (let i = 0; i < 2; i++) {
    for (const e of incoming) if (hidden.has(e.parent)) hidden.add(e.id);
    for (const e of local.values()) if (held.has(e.parent)) held.add(e.id);
  }
  return { cloud: incoming.filter((e) => !hidden.has(e.id)), held, reviews };
}

export async function synchronize(
  local: Entity[],
  state: SyncState,
  remote: Remote,
  mode: "pull" | "upload",
  checkpoint: (
    entities: Entity[],
    state: SyncState,
    final?: boolean,
  ) => void | Promise<void>,
  choices: Resolution = {},
) {
  const incoming = await remote.read(state);
  const byLocal = new Map(local.map((e) => [e.id, e]));
  if (new Set(incoming.map((e) => e.id)).size !== incoming.length)
    throw new SyncConflict("同步标识重复，暂不修改双方数据。");
  const { cloud, held, reviews } = reconcileCreates(
    byLocal,
    incoming,
    state,
    choices,
    mode,
  );
  const reverse = new Map(
    Object.entries(state.bindings).map(([id, b]) => [b.remote, id]),
  );
  for (const e of cloud)
    if (!reverse.has(e.id)) reverse.set(e.id, e.localId || randomUUID());
  const remoteIds = new Map(
    [...reverse].map(([remoteId, id]) => [id, remoteId]),
  );
  if (
    byLocal.size !== local.length ||
    remoteIds.size !== reverse.size ||
    Object.keys(state.bindings).length !==
      new Set(Object.values(state.bindings).map((b) => b.remote)).size
  )
    throw new SyncConflict("同步标识重复，暂不修改双方数据。");
  const translated = new Map<string, Entity>();
  for (const e of cloud)
    translated.set(reverse.get(e.id)!, {
      ...e,
      id: reverse.get(e.id)!,
      parent: reverse.get(e.parent) || "",
    });
  const plans = deletionPlans(
    byLocal,
    translated,
    remoteIds,
    state.bindings,
    mode,
    choices,
  );
  const actions: Array<{
    value: Entity;
    remote?: Entity;
  }> = [];
  for (const id of new Set([
    ...byLocal.keys(),
    ...Object.keys(state.bindings),
    ...translated.keys(),
  ])) {
    const l = byLocal.get(id),
      b = state.bindings[id],
      r = translated.get(id);
    if (plans.covered.has(id)) {
      if (plans.restore.has(id) && (l || r))
        actions.push({
          value: (l ?? r)!,
          remote: r,
        });
      continue;
    }
    const wellknown = (r?.raw || b?.raw)?.wellknownListName;
    if (
      b?.kind === "list" &&
      wellknown &&
      wellknown !== "none" &&
      (!l ||
        (r &&
          !equal(l.fields.displayName, r.fields.displayName) &&
          !equal(l.fields.displayName, b.base.displayName)))
    )
      throw new SyncConflict("Microsoft 内置清单不能重命名或删除。");
    if (
      b?.kind === "list" &&
      r?.raw?.isOwner === false &&
      (!l || (!equal(l.fields, b.base) && !equal(l.fields, r.fields)))
    )
      throw new SyncConflict(
        "他人拥有的微软清单不能改名或删除；任务操作按共享权限执行。",
      );
    if (!b) {
      if (l && r)
        throw new SyncConflict("本地与微软的标识冲突，请先核对未绑定的数据。");
      actions.push({ value: (l ?? r)!, remote: r });
      continue;
    }
    if (!l || !r) throw new SyncConflict("同步映射异常，请重新核对两端状态。");
    const fields = { ...l.fields };
    const base = { ...b.base };
    for (const field of new Set([
      ...Object.keys(base),
      ...Object.keys(fields),
      ...Object.keys(r.fields),
    ])) {
      const here = fields[field],
        there = r.fields[field];
      if (
        equal(here, base[field]) ||
        equal(there, base[field]) ||
        equal(here, there)
      )
        continue;
      const key = createHash("sha256")
        .update(JSON.stringify([id, b.remote, field, base[field], here, there]))
        .digest("hex");
      if (choices[key] === "remote") fields[field] = there;
      else if (choices[key] === "local" && mode === "upload")
        base[field] = there;
      else {
        const label = field.startsWith(stepNotePrefix) ? "步骤备注" : field;
        throw new FieldConflict(
          `${String(l.fields.title || l.fields.displayName || l.kind)}：同一字段在两端发生修改：${label}`,
          { key, field: label, local: here, remote: there },
        );
      }
    }
    try {
      actions.push({
        remote: r,
        value: {
          ...l,
          raw: r.raw,
          fields: mergeFields(base, fields, r.fields),
        },
      });
    } catch (e) {
      if (e instanceof SyncConflict)
        throw new SyncConflict(
          `${String(l.fields.title || l.fields.displayName)}：${e.message}。请核对两端内容后使冲突字段一致。`,
        );
      throw e;
    }
  }
  const retained = new Set(actions.map((a) => a.value.id));
  if (actions.some((a) => a.value.parent && !retained.has(a.value.parent)))
    throw new SyncConflict(
      "父级已删除，但另一端新增了内容。请先恢复父级后再同步。",
    );
  remote.validate?.(actions.map((a) => a.value));
  // Detach every stale child ID before the first CREATE checkpoint. Otherwise
  // retrying after the parent succeeded would interpret children as deletions.
  // Remote restores must also become visible as a unit, even if an unrelated
  // concurrent creation checkpoints before these children are processed.
  for (const id of plans.restore) {
    const item = translated.get(id);
    if (!item) {
      delete state.bindings[id];
      continue;
    }
    byLocal.set(id, item);
    state.bindings[id] = {
      kind: item.kind,
      remote: remoteIds.get(id)!,
      base: item.fields,
      parent: item.parent,
      raw: item.raw,
    };
  }
  // Preflight every conflict before sending any mutations.
  let writes = 0;
  const commit = async (remoteMutation = false) => {
    if (mode === "upload" && remoteMutation)
      await checkpoint([...byLocal.values()], state);
  };
  for (const a of actions.sort(
    (a, b) => rank(a.value.kind) - rank(b.value.kind),
  )) {
    const e = a.value;
    if (held.has(e.id) || (mode === "pull" && !a.remote)) continue;
    const parent = e.parent ? state.bindings[e.parent]?.remote : "";
    if (e.parent && !parent)
      throw new SyncConflict("父级尚未同步，请先上传父级清单。");
    if (!a.remote) {
      state.pending = {
        id: e.id,
        kind: e.kind,
        parent: e.parent,
        attempt: randomUUID(),
        fields: e.kind === "task" ? withoutStepNotes(e.fields) : e.fields,
      };
      await commit(true);
      let id: string;
      try {
        id = await remote.create(e, parent || "");
      } catch (error) {
        if (
          error &&
          typeof error === "object" &&
          "definitive" in error &&
          error.definitive
        ) {
          delete state.pending;
          await commit(true);
        }
        throw error;
      }
      state.bindings[e.id] = {
        remote: id,
        base: remote.committedFields?.(e, {}) ?? e.fields,
        parent: e.parent,
        kind: e.kind,
      };
      delete state.pending;
      byLocal.set(e.id, e);
      writes++;
      await commit(true);
    } else {
      const patch = Object.fromEntries(
        Object.entries(e.fields).filter(
          ([k, v]) => !equal(v, a.remote!.fields[k]),
        ),
      );
      if (mode === "upload" && Object.keys(patch).length) {
        const mutation = await remote.update(
          e,
          remoteIds.get(e.id)!,
          parent || "",
          patch,
        );
        if (mutation !== false) writes++;
      }
      const remoteId = remoteIds.get(e.id)!;
      state.bindings[e.id] = {
        raw: a.remote.raw,
        remote: remoteId,
        base:
          mode === "upload"
            ? (remote.committedFields?.(e, a.remote.fields) ?? e.fields)
            : a.remote.fields,
        parent: e.parent,
        kind: e.kind,
      };
      byLocal.set(e.id, e);
      await commit(mode === "upload" && Object.keys(patch).length > 0);
    }
  }
  for (const [root, tree] of plans.remove) {
    const b = state.bindings[root]!;
    const inCloud = translated.has(root);
    // A cross-list move is create-then-delete. Keep the source until
    // the destination is confirmed, including after process restart.
    if (inCloud && (mode === "pull" || reviews.length)) continue;
    if (inCloud) {
      await remote.remove(
        b.kind,
        b.remote,
        state.bindings[b.parent]?.remote || "",
      );
      writes++;
    }
    // Only checkpoint after removing all descendants. Never publish orphans.
    for (const id of tree) {
      byLocal.delete(id);
      delete state.bindings[id];
    }
    await commit(inCloud);
  }
  if (mode === "upload" && remote.flush)
    writes += await remote.flush([...byLocal.values()], state, () =>
      checkpoint([...byLocal.values()], state),
    );
  state.lastSync = new Date().toISOString();
  await checkpoint([...byLocal.values()], state, true);
  return { writes, entities: [...byLocal.values()], state, reviews };
}
function rank(kind: Entity["kind"]) {
  return kind === "list" ? 0 : kind === "task" ? 1 : 2;
}
