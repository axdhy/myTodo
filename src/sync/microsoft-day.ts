import { createHash } from "./platform.js";
import type { Task, Workspace } from "../types/todo.js";
import {
  FieldConflict,
  SyncConflict,
  type Resolution,
  type SyncState,
} from "./sync-engine.js";

type Day = { day: string; postponed: string };
type Target = { task: Task; remote: string; folder: string; item: string };
type Item = Day & { key: string };
const base = "https://substrate.office.com/todob2/api/v1/taskfolders/";
const folderUrl = (id: string) => base + encodeURIComponent(id) + "/tasks";
const itemUrl = (t: Target) =>
  folderUrl(t.folder) + "/" + encodeURIComponent(t.item);
const local = (t: Task): Day => ({
  day: t.myDay,
  postponed: t.myDayPostponed ?? "",
});
const same = (a: Day, b: Day) => a.day === b.day && a.postponed === b.postponed;
const empty: Day = { day: "", postponed: "" };

export interface MicrosoftDayPlan {
  items: Map<string, Item>;
  known: Set<string>;
  skipped: Set<string>;
  choices: Resolution;
  send: (url: string, body?: object, version?: string) => Promise<Response>;
}

function targets(workspace: Workspace, state: SyncState) {
  const result: Target[] = [];
  const lists = new Set(workspace.lists.map((l) => l.id));
  for (const task of workspace.tasks) {
    const binding = state.bindings[task.id];
    if (
      binding?.kind !== "task" ||
      binding.parent !== task.listId ||
      !lists.has(task.listId)
    )
      continue;
    const list = state.bindings[binding.parent];
    if (
      list?.kind !== "list" ||
      !binding.remote.startsWith(list.remote + "/tasks/")
    )
      continue;
    const match = /^\/v1\.0\/me\/todo\/lists\/([^/]+)\/tasks\/([^/]+)$/.exec(
      binding.remote,
    );
    if (!match) throw new SyncConflict("我的一天关联信息无效。");
    const folder = decodeURIComponent(match[1]!);
    const item = decodeURIComponent(match[2]!);
    if ([folder, item].some((id) => id === "." || id === ".."))
      throw new SyncConflict("任务标识无效。");
    result.push({ task, remote: binding.remote, folder, item });
  }
  return result;
}

// These are calendar days even when the service returns an ISO timestamp.
// Missing fields must not be interpreted as explicit clears.
function date(value: unknown): string {
  if (value === null || value === "") return "";
  if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}(T|$)/.test(value))
    throw new Error("Invalid day");
  const day = value.slice(0, 10);
  if (new Date(day).toISOString().slice(0, 10) !== day)
    throw new Error("Invalid day");
  return day;
}
function parse(row: any, target: Target): Item {
  if (
    row?.Id !== target.item ||
    row.ParentFolderId !== target.folder ||
    typeof row.ChangeKey !== "string" ||
    !/^[\w+/=-]+$/.test(row.ChangeKey)
  )
    throw new Error("Invalid task identity");
  return {
    key: row.ChangeKey,
    day: date(row.CommittedDay),
    postponed: date(row.PostponedDay),
  };
}

async function readFolder(
  plan: MicrosoftDayPlan,
  folder: string,
  rows: Target[],
) {
  const url = new URL(folderUrl(folder));
  const waiting = new Map(rows.map((t) => [t.item, t]));
  const seen = new Set<string>();
  let page = new URL("?maxPageSize=500", url);
  const pages = new Set<string>();
  while (waiting.size && seen.size < 500) {
    if (
      page.origin !== url.origin ||
      page.pathname !== url.pathname ||
      page.username ||
      page.password ||
      page.hash ||
      seen.has(page.href)
    )
      break;
    seen.add(page.href);
    const body = (await (await plan.send(page.href)).json()) as any;
    if (!Array.isArray(body.Value) || !body.Value.length) break;
    const fingerprint = createHash("sha256")
      .update(JSON.stringify(body.Value.map((r: any) => [r?.Id, r?.ChangeKey])))
      .digest("hex");
    if (pages.has(fingerprint)) break;
    pages.add(fingerprint);
    for (const row of body.Value) {
      const target = waiting.get(row?.Id);
      if (!target) continue;
      try {
        plan.items.set(target.remote, parse(row, target));
        waiting.delete(row.Id);
      } catch {
        // Unsupported rows remain pending; do not suppress valid siblings.
      }
    }
    const next =
      body.NextLink || body["@odata.nextLink"] || body["odata.nextLink"];
    const continuation = next || body.DeltaLink || body["@odata.deltaLink"];
    if (typeof continuation !== "string" || !continuation) break;
    page = new URL(continuation, page);
  }
}

function decide(
  plan: MicrosoftDayPlan,
  state: SyncState,
  target: Target,
  cloud: Item,
): Day {
  const { task, remote } = target;
  const here = local(task);
  const there: Day = { day: cloud.day, postponed: cloud.postponed };
  const saved = state.myDay?.[task.id];
  const prior =
    saved?.remote === remote
      ? { day: saved.day, postponed: saved.postponed ?? "" }
      : undefined;
  if (same(here, there)) return here;
  if (prior ? same(here, prior) : same(here, empty)) return there;
  if (
    prior ? same(there, prior) : !plan.known.has(remote) && same(there, empty)
  )
    return here;
  const key = createHash("sha256")
    .update(JSON.stringify(["myDay", task.id, remote, prior, here, there]))
    .digest("hex");
  if (plan.choices[key] === "local") return here;
  if (plan.choices[key] === "remote") return there;
  const describe = (d: Day) => ({
    加入日期: d.day || "无",
    排除日期: d.postponed || "无",
  });
  throw new FieldConflict(task.title + "：请确认要保留的“我的一天”设置。", {
    key,
    field: "我的一天",
    local: describe(here),
    remote: describe(there),
  });
}

export async function planMicrosoftDay(
  workspace: Workspace,
  state: SyncState,
  token: string,
  choices: Resolution = {},
  request: typeof fetch = fetch,
  incremental = false,
): Promise<MicrosoftDayPlan> {
  const plan: MicrosoftDayPlan = {
    choices,
    items: new Map(),
    known: new Set(),
    skipped: new Set(),
    async send(url, body, version) {
      const destination = new URL(url);
      if (
        !destination.href.startsWith(base) ||
        destination.username ||
        destination.password
      )
        throw new Error("Invalid My Day destination");
      const response = await request(url, {
        method: body ? "PATCH" : "GET",
        redirect: "error",
        signal: AbortSignal.timeout(30000),
        headers: {
          Authorization: "Bearer " + token,
          Accept: "application/json",
          ...(body
            ? {
                "Content-Type": "application/json",
                "If-Match": 'W/"' + version + '"',
              }
            : {}),
        },
        ...(body ? { body: JSON.stringify(body) } : {}),
      });
      if (response.status === 412)
        throw new SyncConflict(
          "微软刚更新了这条任务，请重新同步以核对“我的一天”。",
        );
      if (!response.ok)
        throw new Error(
          "Microsoft My Day unavailable (" + response.status + ")",
        );
      return response;
    },
  };
  const folders = new Map<string, Target[]>();
  const all = targets(workspace, state);
  // Include tombstones for deletion preflight: a change to My Day need not
  // change a Graph task's fields. These extra targets are never PATCHed.
  const removed: Target[] = [];
  const known = new Set(all.map((t) => t.task.id));
  for (const [id, binding] of Object.entries(state.bindings)) {
    if (binding.kind !== "task" || known.has(id) || !state.myDay?.[id])
      continue;
    const path = /^\/v1\.0\/me\/todo\/lists\/([^/]+)\/tasks\/([^/]+)$/.exec(
      binding.remote,
    );
    if (!path) continue;
    const folder = decodeURIComponent(path[1]!),
      item = decodeURIComponent(path[2]!);
    if ([folder, item].some((v) => v === "." || v === ".."))
      throw new SyncConflict("任务标识无效。");
    removed.push({
      task: { id } as Task,
      remote: binding.remote,
      folder,
      item,
    });
  }
  for (const target of [...all, ...removed]) {
    plan.known.add(target.remote);
    const previous = state.myDay?.[target.task.id];
    if (
      incremental &&
      known.has(target.task.id) &&
      !previous &&
      same(local(target.task), empty)
    ) {
      // A folder that denied the previous scan should not be polled every minute.
      plan.skipped.add(target.remote);
      continue;
    }
    if (
      incremental &&
      known.has(target.task.id) &&
      previous?.remote === target.remote &&
      same(local(target.task), {
        day: previous.day,
        postponed: previous.postponed ?? "",
      })
    ) {
      plan.skipped.add(target.remote);
      continue;
    }
    const rows = folders.get(target.folder) ?? [];
    rows.push(target);
    folders.set(target.folder, rows);
  }
  for (const [folder, rows] of folders) {
    // A mailbox can expose Graph tasks but deny the corresponding Substrate
    // folder. Keep unavailable rows out of the write set and preserve edits.
    try {
      if (incremental && rows.length === 1) {
        const t = rows[0]!;
        plan.items.set(
          t.remote,
          parse(await (await plan.send(itemUrl(t))).json(), t),
        );
      } else await readFolder(plan, folder, rows);
    } catch {
      /* pending after Graph reconciliation */
    }
  }
  for (const target of all) {
    const cloud = plan.items.get(target.remote);
    if (cloud) decide(plan, state, target, cloud);
  }
  return plan;
}

export async function applyMicrosoftDay(
  plan: MicrosoftDayPlan,
  workspace: Workspace,
  state: SyncState,
  upload: boolean,
  checkpoint: () => Promise<void> | void,
) {
  let writes = 0,
    pending = 0,
    changed = false;
  const all = targets(workspace, state);
  const read = async (t: Target) =>
    parse(await (await plan.send(itemUrl(t))).json(), t);
  const actions: { target: Target; cloud: Item; value: Day }[] = [];
  // A fresh import can create hundreds of bindings at once. Collect them by
  // folder instead of doing a separate request for every new remote task.
  const added = new Map<string, Target[]>();
  for (const target of all) {
    if (plan.known.has(target.remote)) continue;
    const group = added.get(target.folder) ?? [];
    group.push(target);
    added.set(target.folder, group);
  }
  for (const [folder, rows] of added) {
    if (rows.length === 1) continue;
    try {
      await readFolder(plan, folder, rows);
    } catch {
      /* pending */
    }
  }
  for (const target of all) {
    if (plan.skipped.has(target.remote)) {
      if (!state.myDay?.[target.task.id]) pending++;
      continue;
    }
    let cloud = plan.items.get(target.remote);
    if (
      !cloud &&
      !plan.known.has(target.remote) &&
      added.get(target.folder)?.length === 1
    ) {
      try {
        cloud = await read(target);
      } catch {
        /* New binding not visible yet. */
      }
    }
    if (!cloud) {
      pending++;
      continue;
    }
    actions.push({ target, cloud, value: decide(plan, state, target, cloud) });
  }
  const baseline = (state.myDay ??= {});
  const persist = async () => {
    if (changed) await checkpoint();
    changed = false;
  };
  for (const { target, cloud, value } of actions) {
    const { task, remote } = target;
    let actual = cloud;
    const needsWrite = !same(value, cloud);
    if (needsWrite && upload) {
      await persist();
      try {
        if (
          date(value.day) !== value.day ||
          date(value.postponed) !== value.postponed
        )
          throw new Error("Invalid local day");
        // Graph may have updated this task during this same sync. Revalidate
        // the pair and use the *current* change key for the conditional write.
        actual = await read(target);
        if (!same(actual, value)) {
          if (!same(actual, cloud))
            throw new SyncConflict(
              "微软端的“我的一天”已更改，请再次同步后核对。",
            );
          const key = actual.key;
          await plan.send(
            itemUrl(target),
            {
              ChangeKey: key,
              CommittedDay: value.day || null,
              PostponedDay: value.postponed || null,
            },
            key,
          );
          actual = await read(target);
          if (!same(actual, value)) throw new Error("My Day readback mismatch");
          writes++;
        }
      } catch (e) {
        if (e instanceof SyncConflict) throw e;
        pending++;
        continue;
      }
    } else if (needsWrite) pending++;
    if (!same(local(task), value)) {
      task.myDay = value.day;
      task.myDayPostponed = value.postponed;
      changed = true;
    }
    const previous = baseline[task.id];
    if (
      previous?.remote !== remote ||
      previous.day !== actual.day ||
      (previous.postponed ?? "") !== actual.postponed
    ) {
      baseline[task.id] = {
        remote,
        day: actual.day,
        postponed: actual.postponed,
      };
      changed = true;
    }
    if (needsWrite && upload) await persist();
  }
  for (const id of Object.keys(baseline)) {
    if (state.bindings[id]?.kind !== "task") {
      delete baseline[id];
      changed = true;
    }
  }
  await persist();
  return { writes, pending };
}
