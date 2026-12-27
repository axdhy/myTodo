import type { Workspace } from "../types/todo";
import type { SyncState } from "./sync-engine";

export interface LocalRecord {
  account: string;
  workspace: Workspace;
  sync: SyncState;
  removed: string[];
  imports?: Record<string, string>;
}

// Store intentional absences atomically with the document that produced them.
// A missing cache is a new import. Never pair an empty workspace with old bindings.
function missing(workspace: Workspace, state: SyncState) {
  const present = new Set(workspace.lists.map((l) => l.id));
  for (const t of workspace.tasks) {
    present.add(t.id);
    for (const rows of [t.steps, t.attachments, t.sources, t.extensions])
      for (const row of rows || []) present.add(row.id);
  }
  return Object.keys(state.bindings)
    .filter((id) => !present.has(id))
    .sort();
}
export function record(
  account: string,
  workspace: Workspace,
  sync: SyncState,
): LocalRecord {
  return { account, workspace, sync, removed: missing(workspace, sync) };
}
export function checkRecord(account: string, data: LocalRecord) {
  if (
    data.account !== account ||
    !data.workspace.lists.some((l) => l.id === "inbox") ||
    JSON.stringify(data.removed) !==
      JSON.stringify(missing(data.workspace, data.sync))
  )
    throw new Error(
      "本机工作区与同步记录不一致，已停止加载，未向微软发送删除请求。",
    );
}
