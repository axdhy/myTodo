import { createHash } from "./platform.js";
import type { Workspace } from "../types/todo.js";
import {
  FieldConflict,
  SyncConflict,
  type Resolution,
  type SyncState,
} from "./sync-engine.js";

export const base = "https://substrate.office.com/todob2/api/v1/";
const groupPrefix = "microsoft-group-";
type FolderGroup = { Id: string; Name: string; OrderDateTime?: string };
type Folder = {
  Id: string;
  ChangeKey?: string;
  IsDefaultFolder?: boolean;
  IsOwner?: boolean;
  ParentFolderGroupId?: string | null;
  OrderDateTime?: string;
};
export interface MicrosoftOrganization {
  groups: FolderGroup[];
  folders: Folder[];
}
export const localId = (id: string) =>
  groupPrefix + createHash("sha256").update(id).digest("hex").slice(0, 40);

// This is the first-party To Do API, distinct from Microsoft Graph. Never
// attach its EXO-audience token to a pagination URL on another host/path.
export async function readMicrosoftOrganization(
  token: string,
  request: typeof fetch = fetch,
): Promise<MicrosoftOrganization> {
  async function collection(path: string): Promise<any[]> {
    let next: string | undefined = base + path;
    const seen = new Set<string>();
    const items: any[] = [];
    while (next) {
      const url: URL = new URL(next, base);
      if (
        url.origin !== new URL(base).origin ||
        !url.pathname.startsWith(new URL(base).pathname)
      )
        throw new Error("Invalid Microsoft organization pagination URL");
      if (seen.has(url.href))
        throw new Error("Microsoft organization pagination loop");
      seen.add(url.href);
      const response: Response = await request(url.href, {
        headers: {
          Authorization: `Bearer ${token}`,
          Accept: "application/json",
        },
        redirect: "error",
        signal: AbortSignal.timeout(60000),
      });
      if (!response.ok)
        throw new Error(
          `Microsoft organization read failed (${response.status})`,
        );
      const body: any = await response.json();
      if (!Array.isArray(body.Value))
        throw new Error("Invalid Microsoft organization collection");
      items.push(...body.Value);
      next = body.NextLink || body["@odata.nextLink"];
      if (
        !next &&
        body.Value.length >= 50 &&
        typeof body.DeltaLink === "string"
      )
        next = body.DeltaLink;
    }
    return items;
  }
  const groups = await collection("foldergroups");
  const folders = await collection("taskfolders");
  if (
    groups.some(
      (g) =>
        typeof g.Id !== "string" ||
        !g.Id ||
        (g.OrderDateTime != null && typeof g.OrderDateTime !== "string") ||
        typeof g.Name !== "string" ||
        g.Name.length > 500,
    ) ||
    folders.some(
      (f) =>
        typeof f.Id !== "string" ||
        !f.Id ||
        (f.OrderDateTime != null && typeof f.OrderDateTime !== "string") ||
        (f.ParentFolderGroupId != null &&
          typeof f.ParentFolderGroupId !== "string"),
    )
  )
    throw new Error("Invalid Microsoft organization fields");
  const groupIds = new Set(groups.map((g) => g.Id));
  if (
    groupIds.size !== groups.length ||
    new Set(folders.map((f) => f.Id)).size !== folders.length ||
    folders.some(
      (f) => f.ParentFolderGroupId && !groupIds.has(f.ParentFolderGroupId),
    )
  )
    throw new Error("Incomplete Microsoft organization membership");
  return { groups, folders };
}

type Layout = Pick<Workspace, "lists" | "groups">;
type Baseline = NonNullable<SyncState["organization"]>;
const isMicrosoft = (g: { id: string }) => g.id.startsWith(groupPrefix);
export function missingGroupBaseline(workspace: Layout, state: SyncState) {
  return (
    !state.organization &&
    (workspace.groups.some(isMicrosoft) || !!state.groupCreate)
  );
}
const byId = <T extends { id: string }>(rows: T[]) =>
  new Map(rows.map((row) => [row.id, row]));

const newestFirst = (a: FolderGroup | Folder, b: FolderGroup | Folder) =>
  (b.OrderDateTime || "").localeCompare(a.OrderDateTime || "");

// Preflight detects conflicts without advancing the last confirmed layout.
export function applyMicrosoftOrganization(
  workspace: Layout,
  state: SyncState,
  organization: MicrosoftOrganization,
  choices: Resolution = {},
  preflight = false,
) {
  function merge<T>(
    base: T,
    local: T,
    remote: T,
    field: string,
    id: string,
    display: (v: T) => unknown = (v) => v ?? "已删除",
  ): T {
    if (local === base) return remote;
    if (remote === base || local === remote) return local;
    const key = createHash("sha256")
      .update(JSON.stringify(["organization", id, field, base, local, remote]))
      .digest("hex");
    if (choices[key] === "local") return local;
    if (choices[key] === "remote") return remote;
    throw new FieldConflict(field + "在两端都已更改，请选择保留的版本。", {
      key,
      field,
      local: display(local),
      remote: display(remote),
    });
  }
  const groups = [...organization.groups].sort(newestFirst);
  const folders = new Map(
    [...organization.folders]
      .sort(newestFirst)
      .map((f, order) => [f.Id, { ...f, order }]),
  );
  const cloud: Baseline = {
    groups: groups.map((g) => ({ id: localId(g.Id), name: g.Name })),
    folders: [],
  };
  const local = byId(workspace.groups.filter(isMicrosoft));
  const remote = byId(cloud.groups);
  if (missingGroupBaseline(workspace, state))
    throw new SyncConflict("缺少微软分组同步记录，已保留本机分组并暂停同步。");
  const base = state.organization ?? { groups: [], folders: [] };
  const original = byId(base.groups);
  const names = new Map<string, string>();
  let pending = workspace.groups.filter((g) => !isMicrosoft(g)).length;
  for (const id of new Set([
    ...original.keys(),
    ...local.keys(),
    ...remote.keys(),
  ])) {
    const name = merge(
      original.get(id)?.name,
      local.get(id)?.name,
      remote.get(id)?.name,
      "分组名称或删除状态",
      id,
    );
    if (name !== undefined) names.set(id, name);
    if (name !== remote.get(id)?.name) pending++;
  }

  // Compare relative order only for surviving groups, ignoring insertions.
  const shared = (rows: Baseline["groups"]) =>
    rows
      .filter((g) => original.has(g.id) && local.has(g.id) && remote.has(g.id))
      .map((g) => g.id)
      .join(",");
  const sequence = merge(
    shared(base.groups),
    shared(workspace.groups),
    shared(cloud.groups),
    "分组顺序",
    "groups",
    (ids) =>
      ids
        .split(",")
        .map((id) => names.get(id))
        .join(" → "),
  );
  const keepLocalOrder = sequence !== shared(cloud.groups);
  if (keepLocalOrder) pending++;
  const source = keepLocalOrder
    ? [...workspace.groups, ...cloud.groups]
    : [...cloud.groups, ...workspace.groups];
  const nextGroups: Layout["groups"] = [];
  for (const { id } of source) {
    const name = names.get(id);
    if (name !== undefined) {
      nextGroups.push({ id, name });
      names.delete(id);
    }
  }
  // Preserve the insertion point chosen locally for a not-yet-bound group.
  workspace.groups.forEach((g, i) => {
    if (!isMicrosoft(g)) nextGroups.splice(i, 0, g);
  });
  const available = byId(nextGroups);
  const prior = byId(base.folders);
  const skipped = new Set<string>();
  const nextLists = workspace.lists.map((list) => {
    const binding = state.bindings[list.id];
    if (binding?.kind !== "list") return list;
    const folder = folders.get(
      decodeURIComponent(binding.remote.split("/").at(-1)!),
    );
    if (!folder) {
      const saved = prior.get(list.id);
      if (!saved && list.groupId) pending++;
      if (
        saved &&
        (!preflight ||
          saved.groupId !== list.groupId ||
          saved.order !== list.order)
      )
        throw new SyncConflict("微软分组数据缺少已关联的列表，请稍后重试。");
      skipped.add(list.id);
      return list;
    }
    const current = {
      id: list.id,
      groupId: folder.ParentFolderGroupId
        ? localId(folder.ParentFolderGroupId)
        : "",
      order: folder.order,
    };
    cloud.folders.push(current);
    const original = prior.get(list.id);
    const groupId = original
      ? merge(
          original.groupId,
          list.groupId,
          current.groupId,
          list.name + " 的列表所属分组",
          list.id,
          (id) => (id ? (available.get(id)?.name ?? "已删除") : "无分组"),
        )
      : list.groupId || current.groupId;
    const order = original
      ? merge(
          original.order,
          list.order,
          current.order,
          list.name + " 的列表排序",
          list.id,
        )
      : list.groupId && !current.groupId
        ? list.order
        : current.order;
    if (groupId !== current.groupId || order !== current.order) pending++;
    return { ...list, groupId, order };
  });
  if (
    nextLists.some(
      (l) =>
        l.groupId &&
        !available.has(l.groupId) &&
        !(preflight && skipped.has(l.id)),
    )
  )
    throw new SyncConflict(
      "分组已被删除，但仍有列表移入该组。请核对两端后重试。",
    );
  // Do not modify either input until every field has passed preflight.
  if (!preflight) {
    workspace.groups = nextGroups;
    workspace.lists = nextLists;
    state.organization = cloud;
  }
  return { pending };
}
