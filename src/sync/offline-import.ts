import { checkRecord, type LocalRecord } from "./local-record";
import { renewStepIds } from "../utils/steps";

// Only the local record owns this index. Never carry Graph bindings or cursors over.
export function importSnapshot(target: LocalRecord, source: LocalRecord) {
  if (target.account !== "local" || !source.account.startsWith("microsoft:"))
    throw Error("只能从微软账号导入永久离线区。");
  checkRecord("local", target);
  checkRecord(source.account, source);
  const index = (target.imports ??= {});
  const w = target.workspace;
  const key = (kind: string, id: string) =>
    JSON.stringify([source.account, kind, id]);
  const uuid = () => crypto.randomUUID();
  let lists = 0,
    tasks = 0,
    skipped = 0,
    missingFiles = 0;
  for (const group of source.workspace.groups) {
    const k = key("group", group.id);
    if (index[k] && w.groups.some((g) => g.id === index[k])) continue;
    w.groups.push({ id: (index[k] = uuid()), name: group.name });
  }
  for (const list of source.workspace.lists) {
    const k = key("list", list.id);
    if (index[k] && w.lists.some((l) => l.id === index[k])) continue;
    w.lists.push({
      id: (index[k] = uuid()),
      name: list.name,
      color: list.color,
      order: w.lists.length,
      groupId: index[key("group", list.groupId)] || "",
    });
    lists++;
  }
  for (const row of source.workspace.tasks) {
    const k = key("task", row.id);
    if (index[k]) {
      skipped++;
      continue;
    }
    const task = structuredClone(row);
    task.id = index[k] = uuid();
    task.listId = index[key("list", row.listId)] || "inbox";
    renewStepIds(task, uuid);
    task.sources = task.sources?.map((x) => ({ ...x, id: uuid() }));
    task.extensions = task.extensions?.map((x) => ({ ...x, id: uuid() }));
    task.attachments = task.attachments
      .filter((file) => {
        if (file.dataUrl) return true;
        missingFiles++;
        return false;
      })
      .map((file) => ({ ...file, id: uuid(), remote: false }));
    task.hasAttachments = !!task.attachments.length;
    w.tasks.push(task);
    tasks++;
  }
  return { lists, tasks, skipped, missingFiles };
}
