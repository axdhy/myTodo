<script setup lang="ts">
import { computed, nextTick, onMounted, onUnmounted, ref, watch } from "vue";
import {
  Sun,
  Star,
  CalendarDays,
  Infinity as AllIcon,
  CheckCheck,
  House,
  Flag,
  Plus,
  PanelLeft,
  Search,
  Settings,
  HelpCircle,
  Grid2X2,
  List,
  ArrowDownUp,
  MoreHorizontal,
  ChevronDown,
  ChevronRight,
  FolderPlus,
  Lightbulb,
  X,
  Check,
  Printer,
  Download,
  Trash2,
  Copy,
} from "lucide-vue-next";
import { taskFromStep, renewStepIds } from "../utils/steps";
import { fieldTimestamp, calendarDay } from "../utils/graphFields";
import AnchoredPopup from "../components/AnchoredPopup.vue";
import TaskRow from "../components/TaskRow.vue";
import TaskDetail from "../components/TaskDetail.vue";
import { useWorkspace, today } from "../composables/useWorkspace";
import { readViewHash } from "../utils/navigation";
import type {
  Task,
  TodoList,
  Repeat,
  ViewPreferences,
  Settings as SettingsType,
} from "../types/todo";
import { savedAccounts, type Account } from "../sync/auth";
const props = defineProps<{ account: Account }>();
const emit = defineEmits<{ switchAccount: []; offlineWorkspace: [] }>();
async function switchAccount() {
  await save();
  if (!busy.value && saveState.value === "已保存") emit("switchAccount");
}
const {
  importHistory,
  reviews,
  needsReview,
  busy,
  locked,
  sync,
  automatic,
  offline,
  syncExpired,
  message,
  conflict,
  resolveConflict,
  toggleAutomatic,
  workspace: w,
  ready,
  loading,
  initFailed,
  error,
  saveState,
  active,
  selected,
  query,
  task,
  init,
  addTask,
  toggle,
  removeTask,
  save,
  load,
} = useWorkspace(props.account);
const reviewing = ref(false);
const createKinds = {
  list: "清单",
  task: "任务",
  step: "步骤",
  attachment: "附件",
  resource: "来源链接",
  extension: "扩展属性",
};
async function reviewCreates() {
  await sync("pull");
  reviewing.value = !!reviews.value.length && !conflict.value;
}
function decideCreate(key: string, action: "local" | "remote") {
  if (
    busy.value ||
    !confirm(
      action === "local"
        ? "请先在 Microsoft To Do 核实。若微软已创建该项，重新提交可能产生副本。仍要重试吗？"
        : "确认这是同一项吗？关联后将双向同步两端的修改。",
    )
  )
    return;
  reviewing.value = false;
  void sync("upload", false, { [key]: action });
}
const sources = props.account.id === "local" ? savedAccounts() : [];
const imported = ref("");
async function importAll(id: string) {
  try {
    const result = await importHistory(id);
    imported.value =
      "已新增 " +
      result.lists +
      " 个清单、" +
      result.tasks +
      " 项任务，跳过 " +
      result.skipped +
      " 项已导入任务。" +
      (result.missingFiles
        ? "未缓存的附件已跳过 " + result.missingFiles + " 个。"
        : "");
    if (result.tasks) navigate("all");
  } catch (e) {
    imported.value = e instanceof Error ? e.message : String(e);
  }
}
watch(
  [offline, syncExpired, locked, saveState, ready, initFailed],
  () => {
    if (
      !props.account.tokens ||
      (!offline.value && !syncExpired.value) ||
      locked.value ||
      saveState.value !== "已保存" ||
      (!ready.value && !initFailed.value)
    )
      return;
    if (offline.value) emit("offlineWorkspace");
    else emit("switchAccount");
  },
  { immediate: true },
);
const innerWidth = ref(window.innerWidth),
  innerHeight = ref(window.innerHeight);
const multi = ref<string[]>([]),
  editGroup = ref(""),
  draggedList = ref("");
const menuAnchor = ref<HTMLElement>();
const composerFocused = ref(false);
function toggleMenu(kind: string, event: MouseEvent) {
  context.value = null;
  menuAnchor.value = event.currentTarget as HTMLElement;
  menu.value = menu.value === kind ? "" : kind;
}
const dropGroup = ref<string | null>(null);
const menuList = computed(() =>
  context.value?.kind === "list"
    ? w.lists.find((l) => l.id === context.value?.id)
    : undefined,
);
const menuGroup = computed(() =>
  context.value?.kind === "group"
    ? w.groups.find((g) => g.id === context.value?.id)
    : undefined,
);
const menuTask = computed(() =>
  context.value?.kind === "task"
    ? w.tasks.find((t) => t.id === context.value?.id)
    : undefined,
);
function showContext(
  kind: "list" | "group" | "task",
  id: string,
  event: MouseEvent,
) {
  menu.value = "";
  context.value = { kind, id, x: event.clientX, y: event.clientY };
}
function listsIn(groupId: string) {
  return w.lists
    .filter(
      (l) =>
        l.id !== "inbox" &&
        l.wellknownListName !== "flaggedEmails" &&
        l.groupId === groupId,
    )
    .sort((a, b) => a.order - b.order);
}
const siblings = computed(() =>
  menuList.value ? listsIn(menuList.value.groupId) : w.groups,
);
const menuIndex = computed(() =>
  siblings.value.findIndex((row) => row.id === context.value?.id),
);
function shiftItem(offset: -1 | 1) {
  const i = menuIndex.value;
  if (i < 0 || !siblings.value[i + offset]) return;
  if (menuList.value) {
    const items = listsIn(menuList.value.groupId);
    items.splice(i + offset, 0, ...items.splice(i, 1));
    items.forEach((item, order) => {
      item.order = order;
    });
  } else if (menuGroup.value) {
    w.groups.splice(i + offset, 0, ...w.groups.splice(i, 1));
  }
  context.value = null;
}
function ungroup(id: string) {
  context.value = null;
  for (const list of listsIn(id)) moveToGroup(list.id, "");
  w.groups = w.groups.filter((g) => g.id !== id);
}
async function runListAction(action: () => void | Promise<void>) {
  const list = menuList.value;
  if (!list) return;
  navigate(list.id);
  await nextTick();
  if (currentList.value?.id !== list.id) return;
  try {
    await action();
  } catch (e) {
    error.value = String(e);
  }
}
function finishListDrag() {
  draggedList.value = "";
  dropGroup.value = null;
}
function moveToGroup(id: string, groupId: string) {
  finishListDrag();
  context.value = null;
  const list = w.lists.find((l) => l.id === id);
  if (
    !list ||
    id === "inbox" ||
    (groupId && !w.groups.some((g) => g.id === groupId))
  )
    return;
  if (list.groupId !== groupId) {
    list.order =
      Math.max(
        -1,
        ...w.lists.filter((l) => l.groupId === groupId).map((l) => l.order),
      ) + 1;
    list.groupId = groupId;
  }
  collapsed.value = collapsed.value.filter((g) => g !== groupId);
}
function toggleGroup(id: string) {
  const index = collapsed.value.indexOf(id);
  if (index < 0) collapsed.value.push(id);
  else collapsed.value.splice(index, 1);
}
const quickDue = ref(""),
  quickReminder = ref(""),
  quickRepeat = ref<Repeat>("");
const draft = ref(""),
  sidebar = ref(window.innerWidth >= 760),
  completedOpen = ref(true),
  menu = ref(""),
  modal = ref(""),
  name = ref(""),
  suggestions = ref(false),
  collapsed = ref<string[]>([]),
  toast = ref(""),
  dragged = ref(""),
  context = ref<{
    kind: "list" | "group" | "task";
    id: string;
    x: number;
    y: number;
  } | null>(null);
const preference = computed<ViewPreferences>(
  () => w.preferences?.[active.value] || {},
);
function setPreference<K extends keyof ViewPreferences>(
  key: K,
  value: ViewPreferences[K],
) {
  w.preferences ||= {};
  w.preferences[active.value] ||= {};
  w.preferences[active.value]![key] = value;
}
const grid = computed({
    get: () => preference.value.grid || false,
    set: (value: boolean) => setPreference("grid", value),
  }),
  sort = computed({
    get: () => preference.value.sort || "manual",
    set: (value: string) => setPreference("sort", value),
  }),
  reverse = computed({
    get: () => preference.value.reverse || false,
    set: (value: boolean) => setPreference("reverse", value),
  }),
  groupBy = computed({
    get: () => preference.value.groupBy || false,
    set: (value: boolean) => setPreference("groupBy", value),
  });
const themes = [
  { id: "plain", name: "无背景" },
  { id: "mountains", name: "远山" },
  { id: "coast", name: "海岸" },
  { id: "dusk", name: "暮色" },
] as const;
const undo = ref<(() => void) | null>(null);
const colors = [
  "#5d70ba",
  "#416d99",
  "#347b74",
  "#ad5b6a",
  "#9463a8",
  "#bc8151",
  "#59616e",
];
const smart = [
  { id: "myday", name: "我的一天", icon: Sun, color: "#5b777d" },
  { id: "important", name: "重要", icon: Star, color: "#a66072" },
  { id: "planned", name: "计划内", icon: CalendarDays, color: "#498a78" },
  { id: "all", name: "全部", icon: AllIcon, color: "#627ac0" },
  { id: "completed", name: "已完成", icon: CheckCheck, color: "#758879" },
  { id: "flagged", name: "标记的电子邮件", icon: Flag, color: "#b76975" },
  { id: "inbox", name: "任务", icon: House, color: "#6378bd" },
];
const visibleSmart = computed(() =>
  smart
    .filter(
      (s) =>
        !(
          {
            flagged: !w.lists.some(
              (l) => l.wellknownListName === "flaggedEmails",
            ),
            important: !w.settings.showImportant,
            planned: !w.settings.showPlanned,
            all: !w.settings.showAll,
            completed: !w.settings.showCompleted,
          } as Record<string, boolean>
        )[s.id],
    )
    .filter(
      (s) =>
        !w.settings.hideEmpty ||
        ["myday", "inbox"].includes(s.id) ||
        count(s.id) > 0,
    ),
);
const currentList = computed(() => w.lists.find((l) => l.id === active.value));
const heading = computed(() =>
  query.value
    ? "搜索结果"
    : smart.find((s) => s.id === active.value)?.name ||
      currentList.value?.name ||
      "任务",
);
const accent = computed(
  () =>
    preference.value.color ||
    currentList.value?.color ||
    smart.find((s) => s.id === active.value)?.color ||
    "#5d70ba",
);
function mayManage(list?: TodoList) {
  return (
    !!list &&
    list.isOwner !== false &&
    (!list.wellknownListName || list.wellknownListName === "none")
  );
}
const canManageList = computed(() => mayManage(currentList.value));
const isCustom = computed(
  () => !!currentList.value && active.value !== "inbox",
);
watch(
  heading,
  (value) => {
    document.title = value + " · myTodo";
  },
  { immediate: true },
);
function dayKind(t: Task) {
  const day = today();
  if (t.myDayPostponed === day) return "";
  if (t.myDay === day) return "manual";
  return w.settings.dueToday && t.due === day ? "due" : "";
}
function setMyDay(t: Task, added: boolean) {
  t.myDay = added ? today() : "";
  if (added) delete t.myDayPostponed;
  else t.myDayPostponed = today();
}
function belongs(t: Task, id: string) {
  switch (id) {
    case "flagged":
      return w.lists.some(
        (l) => l.id === t.listId && l.wellknownListName === "flaggedEmails",
      );
    case "myday":
      return !!dayKind(t);
    case "important":
      return t.important;
    case "planned":
      return !!t.due || !!t.start;
    case "all":
      return true;
    case "completed":
      return t.completed;
    default:
      return t.listId === id;
  }
}
function count(id: string) {
  return w.tasks.filter(
    (t) => belongs(t, id) && (id === "completed" || !t.completed),
  ).length;
}
const filtered = computed(() =>
  w.tasks
    .filter(
      (t) =>
        active.value !== "planned" ||
        !preference.value.startFilter ||
        preference.value.startFilter === "all" ||
        (preference.value.startFilter === "future"
          ? !!t.start && t.start.slice(0, 10) > today()
          : !t.start || t.start.slice(0, 10) <= today()),
    )
    .filter((t) =>
      query.value
        ? `${t.title} ${t.note} ${t.categories.join(" ")} ${t.steps.map((s) => s.title).join(" ")}`
            .toLowerCase()
            .includes(query.value.toLowerCase())
        : belongs(t, active.value),
    )
    .sort((a, b) => {
      let n =
        sort.value === "modified"
          ? fieldTimestamp(a.lastModifiedAt) - fieldTimestamp(b.lastModifiedAt)
          : sort.value === "completedTime"
            ? fieldTimestamp(a.completedAt) - fieldTimestamp(b.completedAt)
            : sort.value === "start"
              ? (a.start?.slice(0, 10) || "").localeCompare(
                  b.start?.slice(0, 10) || "",
                )
              : sort.value === "title"
                ? a.title.localeCompare(b.title, "zh-CN")
                : sort.value === "due"
                  ? (a.due || "9999").localeCompare(b.due || "9999")
                  : sort.value === "important"
                    ? Number(b.important) - Number(a.important)
                    : sort.value === "created"
                      ? a.createdAt.localeCompare(b.createdAt)
                      : sort.value === "myday"
                        ? Number(!!dayKind(b)) - Number(!!dayKind(a))
                        : a.order - b.order;
      if (w.settings.importantOnTop && a.important !== b.important)
        n = Number(b.important) - Number(a.important);
      return reverse.value ? -n : n;
    }),
);
const pending = computed(() => filtered.value.filter((t) => !t.completed)),
  done = computed(() => filtered.value.filter((t) => t.completed));
const grouping = computed(
  () =>
    preference.value.grouping ??
    (active.value === "completed" ? "completed" : "category"),
);
const groupOptions = {
  category: "类别",
  due: "截止日期",
  list: "列表",
  importance: "重要性",
  completed: "完成日期",
} as const;
function groupLabel(t: Task) {
  if (groupBy.value) {
    switch (grouping.value) {
      case "completed":
        return calendarDay(t.completedAt);
      case "due":
        return t.due || "无截止日期";
      case "list":
        return w.lists.find((l) => l.id === t.listId)?.name || "无列表";
      case "importance":
        return t.important ? "重要" : "普通";
      case "category":
        return t.categories[0] || "无类别";
    }
  }
  if (active.value !== "planned") return "";
  if (!t.due) return "无截止日期";
  if (t.due < today()) return "较早";
  return t.due === today() ? "今天" : "即将到来";
}
const taskGroups = computed(() => {
  const result: Record<string, Task[]> = Object.create(null);
  for (const t of active.value === "completed" ? done.value : pending.value) {
    const key = groupLabel(t);
    (result[key] ||= []).push(t);
  }
  return result;
});
const suggestionTasks = computed(() =>
  w.tasks
    .filter((t) => !t.completed && !dayKind(t) && t.myDayPostponed !== today())
    .slice(0, 12),
);
const settingLabels: { key: keyof SettingsType; label: string }[] = [
  { key: "dark", label: "深色模式" },
  { key: "confirmDelete", label: "在删除前确认" },
  { key: "newOnTop", label: "在顶部添加新任务" },
  { key: "importantOnTop", label: "将带有星标的任务移至顶部" },
  { key: "sound", label: "播放完成提示音" },
  { key: "hideEmpty", label: "自动隐藏空的智能列表" },
  { key: "showImportant", label: "显示“重要”" },
  { key: "showPlanned", label: "显示“计划内”" },
  { key: "showAll", label: "显示“全部”" },
  { key: "showCompleted", label: "显示“已完成”" },
  { key: "dueToday", label: "在“我的一天”显示今天截止的任务" },
];
function navigate(id: string) {
  active.value = id;
  history.pushState(
    {},
    "",
    location.pathname + location.search + "#" + encodeURIComponent(id),
  );
  selected.value = "";
  multi.value = [];
  query.value = "";
  menu.value = "";
  suggestions.value = false;
  context.value = null;
  if (innerWidth.value < 760) sidebar.value = false;
}
function openTask(t: Task, e: MouseEvent) {
  if (e.ctrlKey || e.metaKey) {
    if (multi.value.includes(t.id))
      multi.value = multi.value.filter((id) => id !== t.id);
    else multi.value.push(t.id);
    selected.value = "";
  } else if (e.shiftKey && multi.value.length) {
    const ids = filtered.value.map((t) => t.id),
      a = ids.indexOf(multi.value[0]!),
      b = ids.indexOf(t.id);
    multi.value = ids.slice(Math.min(a, b), Math.max(a, b) + 1);
  } else {
    multi.value = [];
    selected.value = t.id;
  }
}
function promoteStep(id: string) {
  const parent = task.value;
  if (!parent) return;
  const index = parent.steps.findIndex((step) => step.id === id);
  const step = parent.steps[index];
  if (!step?.title.trim()) return;
  const promoted = taskFromStep(parent, step, w.settings.newOnTop);
  w.tasks.push(promoted);
  parent.steps.splice(index, 1);
  const stepNote = parent.stepNotes?.[id];
  if (parent.stepNotes) delete parent.stepNotes[id];
  undo.value = () => {
    w.tasks = w.tasks.filter((item) => item.id !== promoted.id);
    const currentParent = w.tasks.find((item) => item.id === parent.id);
    if (
      currentParent &&
      !currentParent.steps.some((item) => item.id === step.id)
    )
      currentParent.steps.splice(
        Math.min(index, currentParent.steps.length),
        0,
        step,
      );
    if (currentParent && stepNote !== undefined) {
      currentParent.stepNotes ||= {};
      currentParent.stepNotes[id] = stepNote;
    }
  };
  toast.value = "步骤已提升为同一列表中的任务";
}
const deleteDialog = ref<HTMLDialogElement>();
const deletion = ref<{ title: string; label: string; apply: () => void }>();
async function askDelete(title: string, label: string, apply: () => void) {
  if (deletion.value || locked.value) return;
  const original = w.tasks;
  context.value = null;
  menu.value = "";
  deletion.value = {
    title,
    label,
    apply: () => {
      if (locked.value || w.tasks !== original) {
        toast.value = "任务已更新，请重新核对后删除";
        undo.value = null;
        return;
      }
      apply();
    },
  };
  await nextTick();
  if (deleteDialog.value) {
    deleteDialog.value.returnValue = "";
    deleteDialog.value.showModal();
  }
}
function finishDeletion() {
  const request = deletion.value;
  deletion.value = undefined;
  if (deleteDialog.value?.returnValue === "delete") request?.apply();
}
function bulk(action: string) {
  const tasks = w.tasks.filter((t) => multi.value.includes(t.id));
  if (action === "delete") {
    if (!tasks.length) return;
    const ids = new Set(tasks.map((t) => t.id));
    void askDelete(
      "删除选中的 " + tasks.length + " 个任务？",
      "删除任务",
      () => {
        w.tasks = w.tasks.filter((t) => !ids.has(t.id));
        undo.value = () => w.tasks.push(...tasks);
        toast.value = "已删除 " + tasks.length + " 个任务";
        multi.value = [];
      },
    );
  } else
    for (const t of tasks) {
      if (action === "complete" && !t.completed) toggle(t);
      if (action === "important") t.important = true;
      if (action === "today") setMyDay(t, true);
    }
}
async function duplicateList() {
  if (!currentList.value) return;
  const original = currentList.value;
  const id = crypto.randomUUID();
  w.lists.push({
    id,
    name: original.name + "（副本）",
    color: original.color,
    groupId: original.groupId,
    order: Date.now(),
  });
  for (const task of w.tasks.filter((t) => t.listId === original.id)) {
    const clone = JSON.parse(JSON.stringify(task)) as Task;
    clone.id = crypto.randomUUID();
    clone.listId = id;
    renewStepIds(clone);
    clone.sources = clone.sources?.map((r) => ({
      ...r,
      id: crypto.randomUUID(),
    }));
    clone.extensions = clone.extensions?.map((x) => ({
      ...x,
      id: crypto.randomUUID(),
    }));
    clone.attachments = clone.attachments.map((a) => ({
      ...a,
      id: crypto.randomUUID(),
      remote: false,
    }));
    clone.createdAt = new Date().toISOString();
    w.tasks.push(clone);
  }
  navigate(id);
}
function renameGroup(id: string) {
  context.value = null;
  editGroup.value = id;
  name.value = w.groups.find((g) => g.id === id)?.name || "";
  modal.value = "renameGroup";
}
function submit() {
  const item = addTask(draft.value);
  if (item) {
    item.due = quickDue.value || (active.value === "planned" ? today() : "");
    item.reminder = quickReminder.value;
    item.repeat = quickRepeat.value;
  }
  draft.value = "";
  quickDue.value = "";
  quickReminder.value = "";
  quickRepeat.value = "";
}
function openDialog(kind: string) {
  modal.value = kind;
  menu.value = "";
  if (kind === "rename" && !canManageList.value) {
    error.value = "此列表不支持重命名。";
    return;
  }
  name.value = kind === "rename" ? currentList.value?.name || "" : "";
}
function confirmDialog() {
  const text = name.value.trim();
  if (!text) return;
  if (modal.value === "renameGroup") {
    const group = w.groups.find((g) => g.id === editGroup.value);
    if (group) group.name = text;
  } else if (modal.value === "group")
    w.groups.push({ id: crypto.randomUUID(), name: text });
  else if (modal.value === "rename" && currentList.value)
    currentList.value.name = text;
  else {
    const id = crypto.randomUUID();
    w.lists.push({
      id,
      name: text,
      color: colors[w.lists.length % colors.length]!,
      groupId: "",
      order: Date.now(),
    });
    navigate(id);
  }
  modal.value = "";
}
function deleteTask(id: string) {
  const target = w.tasks.find((t) => t.id === id);
  if (!target) return;
  const apply = () => {
    undo.value = removeTask(id) || null;
    toast.value = "任务已删除";
    context.value = null;
  };
  if (w.settings.confirmDelete)
    void askDelete("删除“" + target.title + "”？", "删除任务", apply);
  else apply();
}
function setDue(t: Task, days: 0 | 1 | null) {
  const date = new Date(today() + "T00:00:00Z");
  date.setUTCDate(date.getUTCDate() + (days || 0));
  t.due = days === null ? "" : date.toISOString().slice(0, 10);
  context.value = null;
}
const destinations = computed(() =>
  w.lists.filter(
    (l) =>
      l.wellknownListName !== "flaggedEmails" &&
      l.id !== menuTask.value?.listId,
  ),
);
function canMoveTask(t: Task) {
  const source = w.lists.find((l) => l.id === t.listId);
  return !!source && source.wellknownListName !== "flaggedEmails";
}
async function sendTask(t: Task, event: Event | string, copy: boolean) {
  const target =
    typeof event === "string"
      ? event
      : (event.target as HTMLSelectElement).value;
  const list = destinations.value.find((l) => l.id === target);
  context.value = null;
  if (!list || (!copy && !canMoveTask(t))) return;
  if (
    list.isShared &&
    !confirm("目标是微软共享列表，其他成员将能看到任务内容。继续？")
  )
    return;
  if (copy) {
    await duplicate(t, target);
  } else {
    t.listId = target;
    multi.value = multi.value.filter((id) => id !== t.id);
    if (selected.value === t.id) selected.value = "";
    toast.value = "已移至「" + list.name + "」";
  }
}
function listFromTask(t: Task) {
  context.value = null;
  if (
    !confirm(
      "以任务标题新建列表，将步骤复制为任务，保留原任务和步骤。是否继续？",
    )
  )
    return;
  const id = crypto.randomUUID();
  w.lists.push({
    id,
    name: t.title.slice(0, 500),
    color: colors[w.lists.length % colors.length]!,
    groupId: "",
    order: Date.now(),
  });
  for (const [order, step] of t.steps.entries()) {
    if (step.title.trim())
      w.tasks.push({ ...taskFromStep(t, step, false), listId: id, order });
  }
  navigate(id);
}
async function duplicate(t: Task, target = t.listId) {
  context.value = null;
  menu.value = "";
  try {
    await copyTask(t, target);
    toast.value = "已复制任务";
  } catch (e) {
    error.value = String(e);
  }
}
async function copyTask(t: Task, target: string) {
  const clone = JSON.parse(JSON.stringify(t)) as Task;
  clone.id = crypto.randomUUID();
  clone.listId = target;
  if (target === t.listId)
    clone.title = clone.title.slice(0, 1996) + "（副本）";
  clone.order = Date.now();
  renewStepIds(clone);
  clone.sources = clone.sources?.map((r) => ({
    ...r,
    id: crypto.randomUUID(),
  }));
  clone.extensions = clone.extensions?.map((x) => ({
    ...x,
    id: crypto.randomUUID(),
  }));
  clone.attachments = clone.attachments.map((a) => ({
    ...a,
    id: crypto.randomUUID(),
    remote: false,
  }));
  clone.createdAt = new Date().toISOString();
  if (!w.lists.some((l) => l.id === target))
    throw new Error("目标列表已不存在");
  w.tasks.push(clone);
}
async function deleteList() {
  if (!currentList.value || !canManageList.value || active.value === "inbox")
    return;
  const id = active.value;
  const list = currentList.value;
  await askDelete("删除列表“" + list.name + "”？", "删除列表", () => {
    if (currentList.value !== list || !canManageList.value) return;
    w.tasks = w.tasks.filter((t) => t.listId !== id);
    w.lists = w.lists.filter((l) => l.id !== id);
    navigate("inbox");
  });
}
function reorder(id: string) {
  const from = w.tasks.find((t) => t.id === dragged.value),
    to = w.tasks.find((t) => t.id === id);
  if (from && to && from.listId === to.listId) {
    const tasks = w.tasks
      .filter((t) => t.listId === to.listId && t.id !== from.id)
      .sort((a, b) => a.order - b.order);
    from.listId = to.listId;
    tasks.splice(
      tasks.findIndex((t) => t.id === to.id),
      0,
      from,
    );
    tasks.forEach((t, index) => {
      t.order = index;
    });
    sort.value = "manual";
    reverse.value = false;
  }
  dragged.value = "";
}
function exportData() {
  const blob = new Blob([JSON.stringify(w, null, 2)], {
    type: "application/json",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "mytodo-backup.json";
  a.click();
  URL.revokeObjectURL(url);
  menu.value = "";
}
async function copyError() {
  try {
    await navigator.clipboard.writeText(error.value);
  } catch {
    toast.value = "复制失败，请手动选中错误信息。";
  }
}
async function reloadLatest() {
  if (confirm("重新载入会放弃本页未保存的更改。建议先导出备份。继续？"))
    try {
      if (busy.value) return;
      await load();
      error.value = "";
    } catch (e) {
      error.value = String(e);
    }
}
function printList() {
  window.print();
  menu.value = "";
}
function keydown(e: KeyboardEvent) {
  if (deletion.value) return;
  if (locked.value || conflict.value) return;
  if (reviewing.value) {
    if (e.key === "Escape") reviewing.value = false;
    return;
  }
  if (e.key === "Escape") {
    if (menu.value || context.value) {
      menu.value = "";
      context.value = null;
      menuAnchor.value?.focus();
    } else if (modal.value) modal.value = "";
    else if (task.value) selected.value = "";
    else if (suggestions.value) suggestions.value = false;
    else if (innerWidth.value < 760 && sidebar.value) sidebar.value = false;
    else if (query.value) query.value = "";
    else multi.value = [];
  }
  if (e.ctrlKey && e.key.toLowerCase() === "n") {
    e.preventDefault();
    document.querySelector<HTMLInputElement>(".add-task input")?.focus();
  }
  if (e.ctrlKey && e.key === "f") {
    e.preventDefault();
    document.querySelector<HTMLInputElement>(".search-field")?.focus();
  }
}
function popView() {
  active.value = readViewHash();
  selected.value = "";
  query.value = "";
  menu.value = "";
}
function resized() {
  menu.value = "";
  context.value = null;
  const old = innerWidth.value;
  innerWidth.value = window.innerWidth;
  innerHeight.value = window.innerHeight;
  if (old >= 760 && innerWidth.value < 760) sidebar.value = false;
  else if (old < 760 && innerWidth.value >= 760) sidebar.value = true;
}
function beforeUnload(e: BeforeUnloadEvent) {
  if (ready.value && (locked.value || saveState.value !== "已保存")) {
    e.preventDefault();
    e.returnValue = "";
  }
}
function visibilityChanged() {
  if (document.hidden && ready.value && saveState.value !== "已保存")
    void save();
}
let reminderTimer: ReturnType<typeof setInterval>;
const notified = new Set<string>();
async function enableNotifications() {
  if (!("Notification" in window)) {
    toast.value = "浏览器不支持通知";
    return;
  }
  w.settings.notifications =
    (await Notification.requestPermission()) === "granted";
}
onMounted(async () => {
  await init();
  document.addEventListener("keydown", keydown);
  window.addEventListener("beforeunload", beforeUnload);
  window.addEventListener("popstate", popView);
  window.addEventListener("resize", resized);
  document.addEventListener("visibilitychange", visibilityChanged);
  reminderTimer = setInterval(() => {
    for (const t of w.tasks) {
      if (
        !t.completed &&
        t.reminder &&
        new Date(t.reminder).getTime() <= Date.now() &&
        !notified.has(t.id + t.reminder)
      ) {
        notified.add(t.id + t.reminder);
        toast.value = "提醒：" + t.title;
        if (w.settings.notifications && Notification.permission === "granted")
          new Notification(t.title);
      }
    }
  }, 15000);
});
onUnmounted(() => {
  document.removeEventListener("keydown", keydown);
  window.removeEventListener("beforeunload", beforeUnload);
  window.removeEventListener("popstate", popView);
  window.removeEventListener("resize", resized);
  document.removeEventListener("visibilitychange", visibilityChanged);
  clearInterval(reminderTimer);
});
</script>
<template>
  <div v-if="loading" class="loading-screen">
    <CheckCheck :size="42" /><span>正在打开 myTodo…</span>
  </div>
  <div v-else-if="initFailed" class="loading-screen">
    <span role="alert">无法打开工作区 · {{ error }}</span>
    <button class="text-button" @click="init()">重试</button
    ><button class="text-button" @click="emit('switchAccount')">
      切换账号
    </button>
  </div>
  <div
    v-else-if="ready"
    class="app-shell"
    :inert="
      locked ||
      (props.account.tokens &&
        (offline || syncExpired) &&
        saveState !== '未保存') ||
      undefined
    "
    :class="{ dark: w.settings.dark }"
    :style="{ '--accent': accent }"
    @click="
      if (!($event.target as HTMLElement).closest('.task-composer'))
        composerFocused = false;
    "
  >
    <header class="topbar">
      <div class="top-brand">
        <CheckCheck :size="23" /><strong>myTodo</strong
        ><span class="brand-divider" />
        <span class="top-product">本地版</span>
      </div>
      <div class="top-search">
        <Search :size="16" /><input
          v-model="query"
          class="search-field"
          placeholder="搜索"
          aria-label="搜索任务"
        /><button
          v-if="query"
          class="icon-button"
          @click="query = ''"
          aria-label="清除搜索"
        >
          <X :size="14" /></button
        ><kbd v-else>Ctrl F</kbd>
      </div>
      <div class="top-actions">
        <button :disabled="busy" @click="switchAccount" title="切换账号">
          {{ props.account.name }} · 切换账号
        </button>
        <button
          class="icon-button"
          title="设置"
          aria-label="设置"
          @click="modal = 'settings'"
        >
          <Settings :size="19" /></button
        ><button
          class="icon-button"
          title="帮助"
          aria-label="帮助"
          @click="modal = 'help'"
        >
          <HelpCircle :size="19" />
        </button>
      </div>
    </header>
    <div class="workspace-body" @click="context = null">
      <button
        v-if="sidebar && innerWidth < 760"
        class="sidebar-backdrop"
        aria-label="收起侧栏"
        @click="sidebar = false"
      />
      <aside
        v-if="sidebar"
        id="workspace-sidebar"
        class="sidebar"
        aria-label="列表导航"
      >
        <button
          class="icon-button sidebar-close"
          aria-label="关闭侧栏"
          @click="sidebar = false"
        >
          <X :size="19" />
        </button>
        <div class="sidebar-scroll">
          <nav class="smart-lists">
            <button
              v-for="s in visibleSmart"
              :key="s.id"
              :class="{ active: active === s.id && !query }"
              @click="navigate(s.id)"
            >
              <component
                :is="s.icon"
                :size="19"
                :style="{ color: s.color }"
              /><span>{{ s.name }}</span
              ><small v-if="count(s.id)">{{ count(s.id) }}</small>
            </button>
          </nav>
          <div class="list-divider" />
          <div class="custom-lists">
            <template
              v-for="group in [{ id: '', name: '' }, ...w.groups]"
              :key="group.id"
              ><div
                v-if="group.id"
                role="button"
                tabindex="0"
                class="group-heading"
                :class="{ 'group-drop': dropGroup === group.id }"
                @dragover="
                  if (draggedList) {
                    $event.preventDefault();
                    dropGroup = group.id;
                  }
                "
                @dragleave="
                  if (
                    !($event.currentTarget as HTMLElement).contains(
                      $event.relatedTarget as Node | null,
                    )
                  )
                    dropGroup = null;
                "
                @drop.prevent.stop="
                  if (draggedList) moveToGroup(draggedList, group.id);
                "
                :aria-expanded="!collapsed.includes(group.id)"
                @keydown.enter.self.prevent="toggleGroup(group.id)"
                @keydown.space.self.prevent="toggleGroup(group.id)"
                @contextmenu.prevent.stop="
                  showContext('group', group.id, $event)
                "
                @click="toggleGroup(group.id)"
              >
                <ChevronRight
                  v-if="collapsed.includes(group.id)"
                  :size="14"
                /><ChevronDown v-else :size="14" /><span
                  @dblclick.stop="renameGroup(group.id)"
                  >{{ group.name }}</span
                ><button
                  class="icon-button"
                  title="删除分组，保留列表"
                  @click.stop="ungroup(group.id)"
                >
                  <X :size="12" />
                </button>
              </div>
              <template v-if="!collapsed.includes(group.id)"
                ><button
                  v-for="list in listsIn(group.id)"
                  :key="list.id"
                  class="list-nav"
                  :title="list.name"
                  draggable="true"
                  @dragstart="
                    draggedList = list.id;
                    $event.dataTransfer?.setData('text/plain', list.id);
                  "
                  @dragend="finishListDrag"
                  @contextmenu.prevent.stop="
                    showContext('list', list.id, $event)
                  "
                  :class="{
                    active: active === list.id && !query,
                    grouped: !!group.id,
                  }"
                  @click="navigate(list.id)"
                  @dragover.prevent
                  @drop="
                    if (draggedList) {
                      const from = w.lists.find((l) => l.id === draggedList)!;
                      const order = list.order;
                      list.order = from.order;
                      from.order = order;
                      from.groupId = list.groupId;
                      draggedList = '';
                    } else
                      w.tasks.forEach((t) => {
                        if (t.id === dragged) t.listId = list.id;
                      });
                  "
                >
                  <List
                    :size="18"
                    :style="{
                      color: w.preferences?.[list.id]?.color || list.color,
                    }"
                  /><span>{{ list.name }}</span
                  ><small v-if="count(list.id)">{{ count(list.id) }}</small>
                </button></template
              ></template
            >
            <div v-if="w.lists.length === 1" class="sidebar-hint">
              为工作、生活和灵感<br />创建你的第一个列表。
            </div>
          </div>
        </div>
        <div class="sidebar-footer">
          <button @click="openDialog('list')">
            <Plus :size="20" />新建列表</button
          ><button
            aria-label="创建组"
            title="创建组"
            @click="openDialog('group')"
          >
            <FolderPlus :size="19" />
          </button>
        </div>
        <div v-if="props.account.id === 'local'" class="ms-controls">
          <small>永久离线 · 数据仅保存在本机</small>
          <button
            v-for="source in sources"
            :key="source.id"
            :disabled="busy"
            @click="importAll(source.id)"
          >
            一键导入 {{ source.name }} 的本机历史
          </button>
          <small v-if="sources.length"
            >仅复制本机已有数据，跳过已导入任务，不会上传。</small
          >
          <small role="status" v-if="imported">{{ imported }}</small>
        </div>
        <div v-else-if="props.account.tokens" class="ms-controls">
          <button :disabled="busy" @click="sync('upload')">
            {{ busy ? "正在同步…" : "立即双向同步" }}
          </button>
          <button v-if="needsReview" :disabled="busy" @click="reviewCreates">
            核对创建结果
          </button>
          <details>
            <summary>
              Microsoft To Do · {{ automatic ? "自动" : "手动" }}
            </summary>
            <button :disabled="busy" @click="toggleAutomatic">
              {{ automatic ? "关闭" : "开启" }}自动同步
            </button>
            <button :disabled="busy" @click="sync('pull')">仅拉取</button>
            <button
              :disabled="busy"
              @click="sync('pull', true)"
              title="从微软重新读取全部清单和任务，保留本机待上传修改，不向微软写入"
            >
              完整重新同步（仅拉取）
            </button>
          </details>
          <small v-if="props.account.warning" role="alert">{{
            props.account.warning
          }}</small>
          <small role="status">{{
            offline ? "已断网，正在切换到永久离线模式…" : message
          }}</small>
        </div>
        <div class="sync-state" role="status">
          {{ saveState === "已保存" ? "已保存到本机" : saveState }}
        </div>
      </aside>
      <section
        class="main-panel"
        :data-background="preference.background || 'plain'"
      >
        <div class="workspace-heading">
          <div class="main-heading">
            <div>
              <div class="title-line">
                <button
                  class="icon-button sidebar-toggle"
                  aria-label="切换侧栏"
                  aria-controls="workspace-sidebar"
                  :aria-expanded="sidebar"
                  @click="sidebar = !sidebar"
                >
                  <PanelLeft :size="21" /></button
                ><component
                  :is="smart.find((s) => s.id === active)?.icon || List"
                  :size="28"
                />
                <h1 :title="heading">{{ heading }}</h1>
                <button
                  class="icon-button"
                  aria-label="列表选项菜单"
                  aria-haspopup="dialog"
                  :aria-expanded="menu === 'list'"
                  @click="toggleMenu('list', $event)"
                >
                  <MoreHorizontal :size="23" />
                </button>
              </div>
              <p>
                {{
                  active === "myday" && !query
                    ? new Date().toLocaleDateString("zh-CN", {
                        month: "long",
                        day: "numeric",
                        weekday: "long",
                      })
                    : query
                      ? `找到 ${filtered.length} 个任务`
                      : `${pending.length} 个待办事项`
                }}
              </p>
            </div>
            <button
              v-if="active === 'myday'"
              class="suggestion-button"
              @click="suggestions = !suggestions"
            >
              <Lightbulb :size="19" /> 建议
            </button>
          </div>
          <div class="list-toolbar">
            <select
              v-if="active === 'planned'"
              :value="preference.startFilter || 'all'"
              aria-label="开始日期筛选"
              @change="
                setPreference(
                  'startFilter',
                  ($event.target as HTMLSelectElement).value as
                    'all' | 'ready' | 'future',
                )
              "
            >
              <option value="all">全部计划</option>
              <option value="ready">可以开始</option>
              <option value="future">尚未开始</option>
            </select>
            <div class="view-switch" role="group" aria-label="视图">
              <button
                :aria-pressed="!grid"
                :class="{ chosen: !grid }"
                @click="grid = false"
              >
                <List :size="16" />列表</button
              ><button
                :aria-pressed="grid"
                :class="{ chosen: grid }"
                @click="grid = true"
              >
                <Grid2X2 :size="15" />网格
              </button>

              <button
                aria-haspopup="dialog"
                :aria-expanded="menu === 'sort'"
                @click="toggleMenu('sort', $event)"
              >
                <ArrowDownUp :size="15" />排序</button
              ><button
                :aria-pressed="groupBy"
                :class="{ chosen: groupBy }"
                @click="toggleMenu('grouping', $event)"
              >
                <List :size="15" />分组
              </button>
            </div>
          </div>
        </div>
        <div v-if="sort !== 'manual'" class="sort-indicator">
          <span>{{
            {
              title: "按字母顺序",
              due: "按到期日期",
              important: "按重要性",
              created: "按创建日期",
              modified: "按微软修改时间",
              completedTime: "按完成时间",
              start: "按开始日期",
              myday: "按已添加到我的一天",
            }[sort]
          }}</span
          ><button @click="reverse = !reverse">
            {{ reverse ? "降序 ↓" : "升序 ↑" }}</button
          ><button aria-label="清除排序" @click="sort = 'manual'">
            <X :size="13" />
          </button>
        </div>
        <div
          v-if="active !== 'completed' && active !== 'flagged'"
          class="task-composer"
          @focusin="composerFocused = true"
        >
          <form class="add-task" @submit.prevent="submit">
            <Plus :size="22" /><input
              v-model="draft"
              placeholder="添加任务"
              aria-label="添加任务"
              @keydown.enter="
                ($event.isComposing || $event.keyCode === 229) &&
                $event.preventDefault()
              "
            /><button v-if="draft.trim()" type="submit">添加</button
            ><span v-else class="enter-hint">Enter ↵</span>
          </form>
          <div v-if="composerFocused || draft.trim()" class="quick-options">
            <label
              ><CalendarDays :size="14" />截止日期<input
                v-model="quickDue"
                type="date"
                aria-label="新增任务截止日期" /></label
            ><label
              >提醒<input
                v-model="quickReminder"
                type="datetime-local"
                aria-label="新增任务提醒时间" /></label
            ><select v-model="quickRepeat" aria-label="新增任务重复">
              <option value="">不重复</option>
              <option value="daily">每天</option>
              <option value="weekdays">工作日</option>
              <option value="weekly">每周</option>
              <option value="monthly">每月</option>
              <option value="yearly">每年</option>
            </select>
          </div>
        </div>
        <div v-if="multi.length" class="bulk-toolbar">
          <span>已选择 {{ multi.length }} 项</span
          ><button @click="bulk('complete')">完成</button
          ><button @click="bulk('important')">标记重要</button
          ><button @click="bulk('today')">加入我的一天</button
          ><button class="danger" @click="bulk('delete')">删除</button
          ><button @click="multi = []">取消</button>
        </div>
        <div class="task-scroll">
          <div
            v-for="(items, group) in taskGroups"
            :key="group"
            class="task-group"
          >
            <h3 v-if="group">
              {{ group }} <small>{{ items.length }}</small>
            </h3>
            <div class="task-collection" :class="{ grid }">
              <TaskRow
                v-for="t in items"
                :key="t.id"
                :task="t"
                :selected="selected === t.id"
                :bulk-selected="multi.includes(t.id)"
                :list-name="
                  !currentList
                    ? w.lists.find((l) => l.id === t.listId)?.name
                    : undefined
                "
                @open="openTask(t, $event)"
                @toggle="toggle(t)"
                @star="t.important = !t.important"
                @drag="dragged = $event"
                @drop="reorder"
                @context="showContext('task', t.id, $event)"
              />
            </div>
          </div>
          <div v-if="!filtered.length" class="empty-state">
            <div class="empty-art">
              <Sun
                v-if="active === 'myday'"
                :size="60"
                :stroke-width="1"
              /><Search v-else-if="query" :size="56" :stroke-width="1" /><Flag
                v-else-if="active === 'flagged'"
                :size="56"
                :stroke-width="1"
              /><CheckCheck v-else :size="58" :stroke-width="1" />
            </div>
            <h2>
              {{
                query
                  ? "没有找到匹配的任务"
                  : active === "myday"
                    ? "专注于你的一天"
                    : "清空思绪，从这里开始"
              }}
            </h2>
            <p>
              {{
                query
                  ? "试试其他关键词，搜索标题、步骤、备注和类别。"
                  : active === "myday"
                    ? "把今天想完成的事添加到这里。"
                    : "添加一个任务，迈出计划的第一步。"
              }}
            </p>
            <button
              v-if="active === 'myday' && suggestionTasks.length"
              class="text-button"
              @click="suggestions = true"
            >
              从建议中添加任务 →
            </button>
          </div>
          <div
            v-if="done.length && active !== 'completed'"
            class="completed-section"
          >
            <button @click="completedOpen = !completedOpen">
              <ChevronDown v-if="completedOpen" :size="16" /><ChevronRight
                v-else
                :size="16"
              />已完成 <span>{{ done.length }}</span>
            </button>
            <div v-if="completedOpen" class="task-collection" :class="{ grid }">
              <TaskRow
                v-for="t in done"
                :key="t.id"
                :task="t"
                :selected="selected === t.id"
                :bulk-selected="multi.includes(t.id)"
                @open="openTask(t, $event)"
                @toggle="toggle(t)"
                @star="t.important = !t.important"
                @context="showContext('task', t.id, $event)"
              />
            </div>
          </div>
        </div>
        <footer class="main-footer">
          <span>一步一步，让计划成为日常。</span
          ><span>{{ pending.length }} 项待办 · {{ done.length }} 项完成</span>
        </footer>
      </section>
      <TaskDetail
        v-if="task"
        :key="task.id"
        :task="task"
        :day-kind="dayKind(task)"
        :can-move="canMoveTask(task)"
        :destinations="destinations"
        @send="(target, copy) => sendTask(task!, target, copy)"
        @toggle-day="setMyDay(task, !dayKind(task))"
        @close="selected = ''"
        @toggle="toggle(task)"
        @remove="deleteTask(task.id)"
        @error="error = $event"
        @promote-step="promoteStep"
      />
      <aside v-else-if="suggestions" class="detail-panel suggestions">
        <div class="detail-top">
          <h3><Lightbulb :size="20" />建议</h3>
          <button
            class="icon-button"
            aria-label="关闭建议"
            @click="suggestions = false"
          >
            <X :size="19" />
          </button>
        </div>
        <p class="suggestion-copy">从已有任务中，挑选今天要做的事。</p>
        <button
          v-for="t in suggestionTasks"
          :key="t.id"
          class="suggestion-task"
          @click="setMyDay(t, true)"
        >
          <span
            >{{ t.title
            }}<small>{{
              w.lists.find((l) => l.id === t.listId)?.name
            }}</small></span
          ><Plus :size="20" />
        </button>
        <p v-if="!suggestionTasks.length" class="suggestion-copy">
          所有待办都已安排妥当。
        </p>
      </aside>
    </div>
    <div
      v-if="menu || context"
      class="menu-dismiss"
      @click="
        menu = '';
        context = null;
      "
    />
    <AnchoredPopup
      v-if="menu === 'grouping'"
      :anchor="menuAnchor"
      label="分组方式"
      @close="menu = ''"
    >
      <small>分组方式</small>
      <button
        @click="
          groupBy = false;
          menu = '';
        "
      >
        <Check v-if="!groupBy" :size="15" />取消分组
      </button>
      <template v-for="(name, key) in groupOptions" :key="key">
        <button
          v-if="key !== 'completed' || active === 'completed'"
          @click="
            setPreference('grouping', key);
            groupBy = true;
            menu = '';
          "
        >
          <Check v-if="groupBy && grouping === key" :size="15" />{{ name }}
        </button>
      </template></AnchoredPopup
    >
    <AnchoredPopup
      v-if="menu === 'sort'"
      :anchor="menuAnchor"
      label="排序方式"
      @close="menu = ''"
    >
      <small>排序方式</small
      ><button
        v-for="s in [
          { id: 'manual', name: '自定义顺序' },
          { id: 'important', name: '重要性' },
          { id: 'due', name: '到期日期' },
          { id: 'myday', name: '已添加到“我的一天”' },
          { id: 'title', name: '字母顺序' },
          { id: 'created', name: '创建日期' },
          ...(props.account.tokens
            ? [{ id: 'modified', name: '微软修改时间' }]
            : []),
          { id: 'completedTime', name: '完成时间' },
          { id: 'start', name: '开始日期' },
        ]"
        :key="s.id"
        @click="
          sort = s.id;
          menu = '';
        "
      >
        <Check v-if="sort === s.id" :size="15" /><span
          v-else
          class="icon-spacer"
        />{{ s.name }}
      </button>
    </AnchoredPopup>
    <AnchoredPopup
      v-if="menu === 'list'"
      :anchor="menuAnchor"
      label="列表选项"
      @close="menu = ''"
    >
      <small>列表选项</small
      ><button v-if="isCustom && canManageList" @click="openDialog('rename')">
        重命名列表
      </button>
      <div class="theme-colors">
        <button
          v-for="color in colors"
          :key="color"
          :style="{ background: color }"
          :aria-label="'主题 ' + color"
          @click="setPreference('color', color)"
        >
          <Check v-if="color === accent" :size="13" />
        </button>
      </div>
      <div class="theme-backgrounds" aria-label="背景选择">
        <button
          v-for="theme in themes"
          :key="theme.id"
          :aria-label="'背景：' + theme.name"
          :aria-pressed="(preference.background || 'plain') === theme.id"
          :style="
            theme.id === 'plain'
              ? {}
              : { backgroundImage: 'url(/themes/' + theme.id + '.svg)' }
          "
          @click="setPreference('background', theme.id)"
        >
          <span>{{ theme.name }}</span>
        </button>
      </div>
      <label v-if="isCustom" class="menu-group"
        >移至分组<select v-model="currentList!.groupId">
          <option value="">无分组</option>
          <option v-for="g in w.groups" :key="g.id" :value="g.id">
            {{ g.name }}
          </option>
        </select></label
      ><button v-if="isCustom" @click="duplicateList">
        <Copy :size="17" />复制列表</button
      ><button @click="printList"><Printer :size="17" />打印此列表</button
      ><button @click="exportData"><Download :size="17" />导出任务数据</button
      ><button
        v-if="isCustom && canManageList"
        class="danger"
        @click="deleteList"
      >
        <Trash2 :size="17" />删除列表
      </button>
    </AnchoredPopup>
    <AnchoredPopup
      v-if="context && (menuList || menuGroup)"
      :point="context"
      :label="menuList ? '列表操作' : '分组操作'"
      @close="context = null"
    >
      <strong>{{ menuList?.name ?? menuGroup?.name }}</strong>
      <template v-if="menuList">
        <button
          v-if="mayManage(menuList)"
          @click="runListAction(() => openDialog('rename'))"
        >
          重命名列表
        </button>
        <small>移至分组</small>
        <button
          v-for="g in [{ id: '', name: '无分组' }, ...w.groups]"
          :key="g.id"
          :disabled="menuList.groupId === g.id"
          @click="moveToGroup(menuList.id, g.id)"
        >
          <Check v-if="menuList.groupId === g.id" :size="15" />
          <span v-else class="icon-spacer" />
          {{ g.name }}
        </button>
      </template>
      <button v-else-if="menuGroup" @click="renameGroup(menuGroup.id)">
        重命名组
      </button>
      <button v-if="menuIndex > 0" @click="shiftItem(-1)">
        <ChevronDown class="menu-up" :size="16" />上移
      </button>
      <button v-if="menuIndex + 1 < siblings.length" @click="shiftItem(1)">
        <ChevronDown :size="16" />下移
      </button>
      <template v-if="menuList">
        <button @click="runListAction(duplicateList)">
          <Copy :size="16" />复制列表
        </button>
        <button @click="runListAction(printList)">
          <Printer :size="16" />打印此列表
        </button>
        <button
          v-if="mayManage(menuList)"
          class="danger"
          @click="runListAction(deleteList)"
        >
          <Trash2 :size="16" />删除列表
        </button>
      </template>
      <button v-else-if="menuGroup" @click="ungroup(menuGroup.id)">
        <X :size="16" />取消分组，保留列表
      </button>
    </AnchoredPopup>
    <AnchoredPopup
      v-if="context && menuTask"
      :point="context"
      label="任务操作"
      @close="context = null"
    >
      <button
        @click="
          setMyDay(menuTask, !dayKind(menuTask));
          context = null;
        "
      >
        <Sun :size="16" />{{
          dayKind(menuTask) === "due"
            ? "从我的一天移除（今天到期）"
            : dayKind(menuTask)
              ? "从我的一天移除"
              : "添加到我的一天"
        }}
      </button>
      <button
        @click="
          menuTask.important = !menuTask.important;
          context = null;
        "
      >
        <Star :size="16" />{{ menuTask.important ? "取消重要" : "标记为重要" }}
      </button>
      <button
        @click="
          toggle(menuTask);
          context = null;
        "
      >
        <Check :size="16" />{{
          menuTask.completed ? "标记为未完成" : "标记为已完成"
        }}
      </button>
      <button @click="setDue(menuTask, 0)">
        <CalendarDays :size="16" />今天到期
      </button>
      <button @click="setDue(menuTask, 1)">
        <CalendarDays :size="16" />明天到期
      </button>
      <button v-if="menuTask.due" @click="setDue(menuTask, null)">
        <X :size="16" />移除截止日期
      </button>
      <button @click="listFromTask(menuTask)">
        <List :size="16" />根据此任务创建新列表
      </button>
      <label
        v-if="destinations.length && canMoveTask(menuTask)"
        class="menu-group"
      >
        将任务移动到
        <select @change="sendTask(menuTask, $event, false)">
          <option value="" disabled selected>选择列表</option>
          <option v-for="l in destinations" :key="l.id" :value="l.id">
            {{ l.name }}
          </option>
        </select>
      </label>
      <label v-if="destinations.length" class="menu-group">
        将任务复制到
        <select @change="sendTask(menuTask, $event, true)">
          <option value="" disabled selected>选择列表</option>
          <option v-for="l in destinations" :key="l.id" :value="l.id">
            {{ l.name }}
          </option>
        </select>
      </label>
      <button @click="duplicate(menuTask)"><Copy :size="16" />复制任务</button>
      <button class="danger" @click="deleteTask(context.id)">
        <Trash2 :size="16" />删除任务
      </button>
    </AnchoredPopup>
    <div
      v-if="reviewing && reviews.length"
      class="modal-overlay"
      @click.self="reviewing = false"
    >
      <section class="modal" role="dialog" aria-label="核对创建结果">
        <header>
          <h2>核对创建结果</h2>
          <button class="text-button" @click="reviewing = false">
            稍后处理
          </button>
        </header>
        <p>
          请打开 Microsoft To Do
          核对。仅在确定是同一项时关联。暂缓导入的候选项会在核对后恢复同步。
        </p>
        <article
          v-for="review in reviews"
          :key="review.retryKey"
          class="create-review"
        >
          <strong>{{ createKinds[review.kind] }} · {{ review.title }}</strong>
          <p v-if="review.kind !== 'list'">所属项目 · {{ review.parent }}</p>
          <div v-for="candidate in review.candidates" :key="candidate.key">
            <span>{{ candidate.title }}</span>
            <small
              >{{
                candidate.created
                  ? new Date(candidate.created).toLocaleString()
                  : ""
              }}
              · {{ candidate.reference }}</small
            >
            <button
              class="text-button"
              @click="decideCreate(candidate.key, 'remote')"
            >
              关联此微软项
            </button>
          </div>
          <p v-if="!review.candidates.length">
            暂未找到可关联项。微软数据可能延迟，请稍后再核对。
          </p>
          <button
            class="text-button"
            @click="decideCreate(review.retryKey, 'local')"
          >
            已确认微软未创建，重新提交
          </button>
        </article>
      </section>
    </div>
    <div v-if="conflict" class="modal-overlay">
      <section class="modal" role="dialog" aria-label="同步冲突">
        <h2>{{ conflict.field }} · 请选择保留的版本</h2>
        <p>{{ message }}</p>
        <div v-for="side in ['local', 'remote'] as const" :key="side">
          <pre
            style="max-height: 20vh; overflow: auto; white-space: pre-wrap"
            >{{ JSON.stringify(conflict[side], null, 2) ?? "已删除" }}</pre>
          <button class="text-button" @click="resolveConflict(side)">
            保留{{ side === "local" ? "本机" : "微软" }}版本
          </button>
        </div>
        <button
          @click="
            conflict = undefined;
            if (automatic) toggleAutomatic();
          "
        >
          稍后处理并暂停自动同步
        </button>
      </section>
    </div>
    <div v-if="modal" class="modal-overlay" @click.self="modal = ''">
      <section class="modal">
        <header>
          <h2>
            {{
              {
                settings: "设置",
                help: "关于 myTodo",
                list: "新建列表",
                group: "创建组",
                rename: "重命名列表",
                renameGroup: "重命名分组",
              }[modal]
            }}
          </h2>
          <button class="icon-button" aria-label="关闭弹窗" @click="modal = ''">
            <X :size="20" />
          </button>
        </header>
        <template
          v-if="['list', 'group', 'rename', 'renameGroup'].includes(modal)"
          ><form @submit.prevent="confirmDialog">
            <label
              >名称<input
                v-model="name"
                autofocus
                placeholder="输入名称"
                maxlength="100"
            /></label>
            <footer>
              <button type="button" @click="modal = ''">取消</button
              ><button class="primary-button" :disabled="!name.trim()">
                {{ modal === "rename" ? "保存" : "创建" }}
              </button>
            </footer>
          </form></template
        ><template v-else-if="modal === 'settings'"
          ><h3>常规与智能列表</h3>
          <label v-for="s in settingLabels" :key="s.key" class="setting-row"
            ><span>{{ s.label }}</span
            ><input
              v-model="w.settings[s.key]"
              type="checkbox"
              role="switch" /></label
          ><button class="text-button" @click="enableNotifications">
            {{
              w.settings.notifications ? "浏览器提醒已开启" : "开启浏览器提醒"
            }}</button
          ><small>提醒仅在应用运行时检查。</small
          ><button class="text-button" @click="exportData">
            导出我的数据
          </button></template
        ><template v-else
          ><div class="about-logo"><CheckCheck :size="40" /></div>
          <p>
            myTodo ·
            {{
              props.account.tokens
                ? "微软账号工作区"
                : "本机工作区，数据仅保存在此设备"
            }}
          </p>
          <small
            >快捷键：Ctrl F 搜索 · Enter 添加任务 · Esc 关闭面板</small
          ></template
        >
      </section>
    </div>
    <dialog
      ref="deleteDialog"
      class="delete-confirm"
      aria-labelledby="delete-heading"
      aria-describedby="delete-warning"
      @close="finishDeletion"
      @click.self="deleteDialog?.close()"
    >
      <form v-if="deletion" method="dialog">
        <h2 id="delete-heading">{{ deletion.title }}</h2>
        <p id="delete-warning">
          {{
            deletion.label === "删除列表"
              ? "列表中的所有任务也将被删除，无法撤销。"
              : props.account.tokens
                ? "同步后，Microsoft To Do 中的任务也会删除。"
                : "任务及其步骤和附件将一并删除。"
          }}
        </p>
        <footer>
          <button autofocus value="cancel">取消</button
          ><button value="delete">{{ deletion.label }}</button>
        </footer>
      </form>
    </dialog>
    <div v-if="toast" class="toast">
      {{ toast
      }}<button
        v-if="undo"
        @click="
          undo();
          undo = null;
          toast = '';
        "
      >
        撤销</button
      ><button
        aria-label="关闭提示"
        @click="
          toast = '';
          undo = null;
        "
      >
        <X :size="15" />
      </button>
    </div>
    <div v-if="error" class="error-banner">
      {{ error }}
      <button v-if="saveState === '未保存'" @click="save()">重试保存</button
      ><button @click="exportData">导出备份</button
      ><button @click="copyError">复制诊断信息</button
      ><button @click="reloadLatest">重新载入</button
      ><button aria-label="关闭错误" @click="error = ''">
        <X :size="16" />
      </button>
    </div>
  </div>
</template>

<style scoped>
.delete-confirm {
  position: fixed;
  inset: 0;
  margin: auto;
  width: min(344px, calc(100vw - 32px));
  max-height: calc(100dvh - 32px);
  padding: 0;
  border: 0;
  border-radius: 5px;
  background: var(--surface);
  color: var(--text);
  box-shadow:
    0 14px 38px #0004,
    0 2px 6px #0002;
}
.delete-confirm::backdrop {
  background: rgb(0 0 0 / 38%);
}
.delete-confirm form {
  padding: 22px 20px 32px;
}
.delete-confirm h2 {
  font-size: 16px;
  font-weight: 650;
  line-height: 1.5;
  margin: 0;
  overflow-wrap: anywhere;
  max-height: 30vh;
  overflow: auto;
}
.delete-confirm p {
  font-size: 15px;
  line-height: 1.5;
  margin: 12px 0 34px;
  color: color-mix(in srgb, var(--text) 75%, var(--surface));
}
.delete-confirm footer {
  display: flex;
  justify-content: flex-end;
  gap: 10px;
}
.delete-confirm button {
  background: var(--line);
  font-weight: 600;
  font-size: 15px;
  padding: 0 14px;
  height: 38px;
  border-radius: 5px;
}
.delete-confirm button[value="delete"] {
  background: #b10e09;
  color: white;
}
.delete-confirm button:hover {
  filter: brightness(0.92);
}

.create-review {
  border-top: 1px solid var(--line);
  padding: 14px 0;
  overflow-wrap: anywhere;
}
.create-review div {
  display: grid;
  gap: 5px;
  padding: 10px 0;
  justify-items: start;
}
.ms-controls {
  display: grid;
  gap: 6px;
  padding: 12px 16px;
  border-top: 1px solid var(--line);
  font-size: 13px;
  overflow-wrap: anywhere;
}
.ms-controls button,
.ms-controls summary {
  cursor: pointer;
  color: var(--accent, #536cba);
  padding: 5px;
}
.ms-controls small {
  color: var(--muted);
}
</style>
