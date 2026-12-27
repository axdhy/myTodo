import type { Step, Task } from "../types/todo.js";

// A promoted step is a new task, never a clone of its parent's remote identity.
export function taskFromStep(
  parent: Task,
  step: Step,
  newOnTop: boolean,
): Task {
  const now = new Date().toISOString();
  return {
    id: crypto.randomUUID(),
    listId: parent.listId,
    title: step.title,
    completed: step.completed,
    status: step.completed ? "completed" : "notStarted",
    completedAt: step.completed ? step.checkedAt || now : "",
    important: false,
    importance: "normal",
    myDay: "",
    due: "",
    reminder: "",
    repeat: "",
    note: parent.stepNotes?.[step.id]
      ? `<p>${parent.stepNotes[step.id]!.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll("\n", "<br>")}</p>`
      : "",
    steps: [],
    attachments: [],
    categories: [],
    assignee: "",
    createdAt: now,
    order: newOnTop ? -Date.now() : Date.now(),
  };
}

// Use live objects at commit time so editing/refreshing cannot resurrect stale steps.
export function orderedSteps(steps: Step[], ids: string[]): Step[] {
  const byId = new Map(steps.map((step) => [step.id, step]));
  const ordered = ids.flatMap((id) => {
    const step = byId.get(id);
    byId.delete(id);
    return step ? [step] : [];
  });
  return [...ordered, ...byId.values()];
}

// Reuse the existing step IDs and normal sync binding; copies get the usual new local IDs.
export function renewStepIds(
  task: Task,
  generate: () => string = () => crypto.randomUUID(),
) {
  const notes = { ...(task.stepNotes || {}) };
  task.steps = task.steps.map((step) => {
    const id = generate();
    if (Object.hasOwn(notes, step.id)) {
      notes[id] = notes[step.id]!;
      delete notes[step.id];
    }
    return { ...step, id };
  });
  if (task.stepNotes) task.stepNotes = notes;
}
