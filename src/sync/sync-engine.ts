import { stepNotePrefix } from "./step-notes.js";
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
export interface SyncState {
  automatic?: boolean;
  myDay?: Record<string, { remote: string; day: string; postponed?: string }>;
  groupCreate?: { id: string; name: string; order: string; remote?: string };
  bindings: Record<string, Binding>;
  organization?: {
    groups: { id: string; name: string }[];
    folders: { id: string; groupId: string; order: number }[];
  };
  pending?: { id: string; kind: string; parent: string };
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
// Each successful remote operation is checkpointed before the next one. A lost
// create response is deliberately blocked, since Graph POST has no idempotency key.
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
  if (state.pending)
    throw new SyncConflict(
      "上次创建结果不确定，请核对 Microsoft To Do 后再恢复同步，避免重复创建。",
    );
  const cloud = await remote.read(state);
  const byLocal = new Map(local.map((e) => [e.id, e]));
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
    new Set(cloud.map((e) => e.id)).size !== cloud.length ||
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
      (!l || !equal(l.fields, r.fields))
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
    if (mode === "pull" && !a.remote) continue;
    const parent = e.parent ? state.bindings[e.parent]?.remote : "";
    if (e.parent && !parent)
      throw new SyncConflict("父级尚未同步，请先上传父级清单。");
    if (!a.remote) {
      state.pending = { id: e.id, kind: e.kind, parent: e.parent };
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
    if (inCloud && mode === "pull") continue; // retain a local deletion until upload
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
  return { writes, entities: [...byLocal.values()], state };
}
function rank(kind: Entity["kind"]) {
  return kind === "list" ? 0 : kind === "task" ? 1 : 2;
}
