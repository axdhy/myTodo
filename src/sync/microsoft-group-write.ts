import type { Workspace } from "../types/todo.js";
import {
  base,
  localId,
  readMicrosoftOrganization,
  type MicrosoftOrganization,
} from "./microsoft-groups.js";
import { SyncConflict, type SyncState } from "./sync-engine.js";

const changed = () =>
  new SyncConflict("微软分组或列表刚刚发生变化，已保留本站修改，请重新同步。");
const unconfirmed = () =>
  new SyncConflict("微软尚未确认分组修改，已保留本站修改，请核对后重试。");
type Layout = Pick<Workspace, "lists" | "groups">;
const pathId = (value: string) => {
  if (!value || value === "." || value === "..") throw changed();
  return encodeURIComponent(value);
};
const time = (v?: string) => Date.parse(v || "") || 0;
const newest = (a: { OrderDateTime?: string }, b: { OrderDateTime?: string }) =>
  time(b.OrderDateTime) - time(a.OrderDateTime);
const native = (state: SyncState, id: string) => {
  const b = state.bindings[id];
  return b?.kind === "list"
    ? decodeURIComponent(b.remote.split("/").at(-1)!)
    : "";
};

// A lost POST response must never cause another POST. The request's unique
// ordering timestamp is part of reconciliation; a name alone is not an ID.
export function recoverGroupCreate(
  w: Layout,
  state: SyncState,
  cloud: MicrosoftOrganization,
) {
  const p = state.groupCreate;
  if (!p) return;
  const candidates = cloud.groups.filter((g) =>
    p.remote
      ? g.Id === p.remote
      : g.Name === p.name &&
        time(g.OrderDateTime) === time(p.order) &&
        !state.organization?.groups.some((v) => v.id === localId(g.Id)),
  );
  const old = w.groups.find((g) => g.id === p.id);
  if (!old || candidates.length !== 1 || candidates[0]!.Name !== p.name)
    throw new SyncConflict(
      "创建分组的结果尚未确认。请先在微软核对，系统不会重复创建。",
    );
  const id = localId(candidates[0]!.Id);
  if (w.groups.some((g) => g.id === id && g !== old)) throw changed();
  old.id = id;
  for (const l of w.lists) if (l.groupId === p.id) l.groupId = id;
  state.organization?.groups.unshift({ id, name: p.name });
  delete state.groupCreate;
}

// Assign timestamps only where relative order differs. Do not rewrite an
// entire mailbox when a single item moves to another group.
function reorder<T extends { Id: string; OrderDateTime?: string }>(
  desired: T[],
) {
  const dates = new Map<string, string>();
  const current = [...desired].sort(newest);
  if (current.every((row, i) => row.Id === desired[i]!.Id)) return dates;
  let next =
    Math.max(Date.now(), ...desired.map((o) => time(o.OrderDateTime))) + 1000;
  for (let i = desired.length - 2; i >= 0; i--) {
    const row = desired[i]!,
      below = desired[i + 1]!;
    if (
      time(row.OrderDateTime) <=
      time(dates.get(below.Id) || below.OrderDateTime)
    ) {
      dates.set(row.Id, new Date(next).toISOString());
      next += 1000;
    }
  }
  return dates;
}

export async function writeMicrosoftOrganization(
  w: Layout,
  state: SyncState,
  initial: MicrosoftOrganization,
  token: string,
  checkpoint: () => Promise<void> | void,
  request: typeof fetch = fetch,
) {
  const read = () => readMicrosoftOrganization(token, request);
  let writes = 0,
    pending = 0;
  const send = async (
    path: string,
    method: "PATCH" | "POST" | "DELETE",
    body?: object,
    key?: string,
  ) => {
    const response = await request(base + path, {
      method,
      redirect: "error",
      signal: AbortSignal.timeout(30000),
      headers: {
        Authorization: "Bearer " + token,
        "Content-Type": "application/json",
        ...(key ? { "If-Match": 'W/"' + key + '"' } : {}),
      },
      ...(body ? { body: JSON.stringify(body) } : {}),
    });
    if (!response.ok) {
      if (
        method === "POST" &&
        [400, 401, 403, 404, 422, 429].includes(response.status)
      ) {
        delete state.groupCreate;
        await checkpoint();
      }
      if (response.status === 412 || response.status === 409) throw changed();
      throw new Error(
        "Microsoft organization request failed (" + response.status + ")",
      );
    }
    writes++;
    return response;
  };
  let expected = initial;
  const assertLayout = (fresh: MicrosoftOrganization) => {
    const signature = (o: MicrosoftOrganization) =>
      JSON.stringify(
        o.groups.map((g) => [g.Id, g.Name, time(g.OrderDateTime)]).sort(),
      );
    if (signature(expected) !== signature(fresh)) throw changed();
  };
  if (state.groupCreate) throw unconfirmed();
  for (const group of w.groups) {
    if (expected.groups.some((g) => localId(g.Id) === group.id)) continue;
    // Never infer a missing server ID from a user-provided string.
    const fresh = await read();
    assertLayout(fresh);
    const rank = w.groups.indexOf(group);
    const stamps = new Map(
      fresh.groups.map((g) => [localId(g.Id), time(g.OrderDateTime)]),
    );
    const earlier = w.groups
      .slice(0, rank)
      .reverse()
      .find((g) => stamps.has(g.id));
    const later = w.groups.slice(rank + 1).find((g) => stamps.has(g.id));
    const high = earlier && stamps.get(earlier.id);
    const low = later && stamps.get(later.id);
    const order = new Date(
      high && (!low || high - low > 1)
        ? low
          ? Math.floor((high + low) / 2)
          : high - 1000
        : Math.max(
            Date.now(),
            ...fresh.groups.map((g) => time(g.OrderDateTime) + 1000),
          ),
    ).toISOString();
    state.groupCreate = { id: group.id, name: group.name, order };
    await checkpoint();
    const response = await send("foldergroups", "POST", {
      Name: group.name,
      OrderDateTime: order,
    });
    const created = await response.json();
    if (!created?.Id || typeof created.Id !== "string") throw unconfirmed();
    state.groupCreate.remote = created.Id;
    await checkpoint();
    const verified = await read();
    recoverGroupCreate(w, state, verified);
    await checkpoint();
    expected = {
      ...expected,
      groups: [
        ...expected.groups,
        verified.groups.find((g) => g.Id === created.Id)!,
      ],
    };
    assertLayout(verified);
  }
  const byGroup = new Map(expected.groups.map((g) => [localId(g.Id), g]));
  const groupDates = reorder(w.groups.map((g) => byGroup.get(g.id)!));
  for (const group of w.groups) {
    const before = byGroup.get(group.id)!;
    const order = groupDates.get(before.Id);
    if (group.name === before.Name && !order) continue;
    const fresh = await read();
    assertLayout(fresh);
    await send("foldergroups/" + pathId(before.Id), "PATCH", {
      Name: group.name,
      ...(order ? { OrderDateTime: order } : {}),
    });
    const after = await read(),
      saved = after.groups.find((g) => g.Id === before.Id);
    if (
      !saved ||
      saved.Name !== group.name ||
      (order && time(saved.OrderDateTime) !== time(order))
    )
      throw unconfirmed();
    expected = {
      ...expected,
      groups: expected.groups.map((g) => (g.Id === before.Id ? saved : g)),
    };
    assertLayout(after);
  }

  // Newly created Graph lists can appear after the initial organization GET.
  const fresh = await read();
  assertLayout(fresh);
  const folders = new Map(expected.folders.map((f) => [f.Id, f]));
  const ids = new Set(state.organization?.folders.map((l) => l.id));
  for (const list of w.lists) {
    const id = native(state, list.id);
    if (!ids.has(list.id) && !folders.has(id)) {
      const created = fresh.folders.find((f) => f.Id === id);
      if (created && !created.ParentFolderGroupId) folders.set(id, created);
    }
  }
  const eligible = w.lists.filter(
    (l) =>
      !l.owner &&
      l.id !== "inbox" &&
      (!l.wellknownListName || l.wellknownListName === "none") &&
      native(state, l.id),
  );
  for (const group of ["", ...w.groups.map((g) => g.id)]) {
    const target = byGroup.get(group)?.Id || null;
    const rows = eligible
      .filter((l) => l.groupId === group)
      .sort((a, b) => a.order - b.order);
    const ordered = rows.flatMap((l) => folders.get(native(state, l.id)) ?? []);
    const dates = reorder(ordered);
    for (const list of rows) {
      const id = native(state, list.id),
        before = folders.get(id);
      if (!before) {
        pending++;
        continue;
      }
      const move = (before.ParentFolderGroupId || null) !== target,
        order = dates.get(id);
      if (!move && !order) continue;
      if (
        list.isOwner === false ||
        before.IsOwner !== true ||
        before.IsDefaultFolder ||
        !before.ChangeKey
      ) {
        pending++;
        continue;
      }
      const live = await read();
      assertLayout(live);
      const current = live.folders.find((f) => f.Id === id);
      if (
        !current?.IsOwner ||
        current.IsDefaultFolder ||
        current.ChangeKey !== before.ChangeKey ||
        (current.ParentFolderGroupId || null) !==
          (before.ParentFolderGroupId || null)
      )
        throw changed();
      await send(
        "taskfolders/" + pathId(id),
        "PATCH",
        {
          ChangeKey: current.ChangeKey,
          ...(move ? { ParentFolderGroupId: target } : {}),
          ...(order ? { OrderDateTime: order } : {}),
        },
        current.ChangeKey,
      );
      const saved = (await read()).folders.find((f) => f.Id === id);
      if (
        !saved ||
        (saved.ParentFolderGroupId || null) !== target ||
        (order && time(saved.OrderDateTime) !== time(order))
      )
        throw unconfirmed();
      folders.set(id, saved);
    }
  }
  // Only dissolve explicitly removed, previously synchronized, empty groups.
  // A list added on another device since the preflight blocks deletion.
  for (const g of initial.groups) {
    const id = localId(g.Id);
    if (w.groups.some((row) => row.id === id)) continue;
    if (!state.organization?.groups.some((row) => row.id === id))
      throw changed();
    const live = await read();
    assertLayout(live);
    if (live.folders.some((f) => f.ParentFolderGroupId === g.Id))
      throw new SyncConflict("微软分组仍有列表，已暂停解散。请核对列表归属。");
    await send("foldergroups/" + pathId(g.Id), "DELETE");
    expected = {
      ...expected,
      groups: expected.groups.filter((v) => v.Id !== g.Id),
    };
    assertLayout(await read());
  }
  const after = await read();
  assertLayout(after);
  if (!pending) {
    const order = [...after.folders].sort(newest);
    const baseline = new Map(state.organization?.folders.map((f) => [f.id, f]));
    const updates = [];
    for (const l of w.lists) {
      const rank = order.findIndex((f) => f.Id === native(state, l.id));
      if (rank < 0) continue;
      const f = order[rank]!;
      const remoteGroup = f.ParentFolderGroupId
        ? localId(f.ParentFolderGroupId)
        : "";
      const prior = baseline.get(l.id);
      if (
        remoteGroup !== l.groupId ||
        (prior &&
          time(f.OrderDateTime) !== time(folders.get(f.Id)?.OrderDateTime))
      )
        throw changed();
      updates.push({ list: l, rank });
    }
    for (const { list, rank } of updates) list.order = rank;
    state.organization = {
      groups: [...after.groups]
        .sort(newest)
        .map((g) => ({ id: localId(g.Id), name: g.Name })),
      folders: updates.map(({ list }) => ({
        id: list.id,
        groupId: list.groupId,
        order: list.order,
      })),
    };
    await checkpoint();
  }
  return { writes, pending };
}
