import { importSnapshot } from "../sync/offline-import";
import { record, checkRecord, type LocalRecord } from "../sync/local-record";
import { renewStepIds } from "../utils/steps";
import { computed, reactive, ref, watch, onScopeDispose } from "vue";
import { readViewHash } from "../utils/navigation";
import { nextDue } from "../utils/recurrence";
import { defaultSettings, type Workspace, type Task } from "../types/todo";
export const today = () => {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
};
import type { Account } from "../sync/auth";
import { syncMicrosoft } from "../sync/microsoft";
import {
  FieldConflict,
  type SyncState,
  type CreateReview,
  type Resolution,
} from "../sync/sync-engine";
export function useWorkspace(session: Account) {
  const account = session.id;
  const microsoft = account.startsWith("microsoft:") && !!session.tokens;
  if (account !== "local" && !microsoft) throw Error("工作区账号无效");
  let imports: LocalRecord["imports"];
  let state: SyncState = { bindings: {} };
  const busy = ref(false),
    locked = ref(false),
    message = ref("等待读取微软任务"),
    conflict = ref<FieldConflict["detail"]>(),
    automatic = ref(true);
  const reviews = ref<CreateReview[]>([]);
  const needsReview = ref(false);
  let choices: Resolution = {};
  let interruptedDecision: Resolution = {};
  const offline = ref(!navigator.onLine);
  const syncExpired = ref(!!session.expired?.());
  function checkExpiry() {
    if (session.expired?.()) syncExpired.value = true;
    return syncExpired.value;
  }
  function activity(event: Event) {
    if (!event.isTrusted || document.hidden || checkExpiry()) return;
    session.touch?.();
  }
  const events = ["pointerdown", "keydown", "focus"] as const;
  let expiryTimer: ReturnType<typeof setInterval> | undefined;
  if (microsoft) {
    for (const name of events) window.addEventListener(name, activity);
    expiryTimer = setInterval(checkExpiry, 30000);
  }
  function disconnected() {
    offline.value = true;
  }

  function autoSync() {
    if (
      !automatic.value ||
      conflict.value ||
      document.hidden ||
      offline.value ||
      disposed ||
      !ready.value ||
      busy.value ||
      document.querySelector(
        "dialog[open],.modal-overlay,.popup,.sorting-steps,[contenteditable=true]:focus",
      )
    )
      return;

    void sync("upload");
  }
  let disposed = false;
  let timer: ReturnType<typeof setInterval> | undefined;
  onScopeDispose(() => {
    disposed = true;
    session.dispose?.();
    clearInterval(timer);
    clearInterval(expiryTimer);
    for (const name of events) window.removeEventListener(name, activity);
    window.removeEventListener("offline", disconnected);
    document.removeEventListener("visibilitychange", autoSync);
    db?.close();
  });
  const workspace = reactive<Workspace>({
    lists: [
      { id: "inbox", name: "任务", color: "#6378bd", groupId: "", order: 0 },
    ],
    groups: [],
    tasks: [],
    settings: { ...defaultSettings },
  });
  const ready = ref(false),
    loading = ref(true),
    initFailed = ref(false),
    error = ref(""),
    saveState = ref("已保存"),
    active = ref(readViewHash()),
    selected = ref(""),
    query = ref("");
  let db: IDBDatabase;
  let writing = Promise.resolve();
  let revision = 0;
  let hydrating = false;
  async function init() {
    loading.value = true;
    try {
      db = await new Promise<IDBDatabase>((resolve, reject) => {
        const req = indexedDB.open("mytodo-local", 1);
        req.onupgradeneeded = () => req.result.createObjectStore("workspaces");
        req.onerror = () => reject(req.error);
        req.onsuccess = () => resolve(req.result);
      });
      await load();
      initFailed.value = false;
      ready.value = true;
      if (microsoft) {
        window.addEventListener("offline", disconnected);
        document.addEventListener("visibilitychange", autoSync);
        offline.value = !navigator.onLine;
        if (!state.lastSync || !state.bindings.inbox) void sync("pull");
        else if (automatic.value) autoSync();
        else message.value = "已打开本机数据，自动同步已关闭。";
        timer = setInterval(autoSync, 60000);
      }
    } catch (e) {
      error.value = String(e);
      initFailed.value = true;
    } finally {
      loading.value = false;
    }
  }
  async function load() {
    await writing;
    const data = await new Promise<LocalRecord | undefined>(
      (resolve, reject) => {
        const req = db
          .transaction("workspaces")
          .objectStore("workspaces")
          .get(account);
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      },
    );
    if (data) {
      checkRecord(account, data);
      hydrating = true;
      try {
        Object.assign(workspace, data.workspace);
        state = microsoft ? data.sync : { bindings: {} };
        needsReview.value = !!(state.pending || state.unconfirmed?.length);
        reviews.value = [];
        if (account === "local") imports = data.imports;
        automatic.value = state.automatic !== false;
      } finally {
        hydrating = false;
      }
      saveState.value = "已保存";
    }
  }

  function store(snapshot: Workspace, sync: SyncState, index = imports) {
    return new Promise<void>((resolve, reject) => {
      const tx = db.transaction("workspaces", "readwrite");
      tx.oncomplete = () => resolve();
      tx.onabort = () => reject(tx.error);
      tx.objectStore("workspaces").put(
        JSON.parse(
          JSON.stringify({
            ...record(account, snapshot, sync),
            ...(account === "local" ? { imports: index } : {}),
          }),
        ),
        account,
      );
    });
  }
  async function importHistory(sourceId: string) {
    if (
      account !== "local" ||
      busy.value ||
      locked.value ||
      !ready.value ||
      !sourceId.startsWith("microsoft:")
    )
      throw Error("只能在永久离线区导入微软历史。");
    busy.value = true;
    locked.value = true;
    try {
      await writing;
      if (saveState.value !== "已保存") throw Error("请先保存本机修改。");
      const source = await new Promise<LocalRecord | undefined>(
        (resolve, reject) => {
          const read = db
            .transaction("workspaces", "readonly")
            .objectStore("workspaces")
            .get(sourceId);
          read.onsuccess = () => resolve(read.result);
          read.onerror = () => reject(read.error);
        },
      );
      if (!source) throw Error("此账号在本机还没有保存过任务。");
      if (source.account !== sourceId)
        throw Error("微软账号缓存不匹配，已取消导入。");
      const target = record("local", JSON.parse(JSON.stringify(workspace)), {
        bindings: {},
      });
      target.imports = { ...imports };
      const result = importSnapshot(target, source);
      await store(target.workspace, target.sync, target.imports);
      imports = target.imports;
      hydrating = true;
      Object.assign(workspace, target.workspace);
      return result;
    } finally {
      hydrating = false;
      locked.value = false;
      busy.value = false;
    }
  }
  function save() {
    if (!ready.value || hydrating || locked.value) return writing;
    const current = ++revision;
    saveState.value = "正在保存";
    writing = writing.then(async () => {
      if (current !== revision) return;
      try {
        await store(workspace, state);
        if (current === revision) saveState.value = "已保存";
      } catch (e) {
        saveState.value = "未保存";
        error.value = "本机保存失败，请导出备份。" + String(e);
      }
    });
    return writing;
  }
  function toggleAutomatic() {
    if (busy.value) return;
    automatic.value = !automatic.value;
    state.automatic = automatic.value;
    void save();
    if (automatic.value) autoSync();
  }
  async function sync(
    mode: "pull" | "upload",
    full = false,
    decision: Resolution = {},
  ) {
    if (
      !microsoft ||
      offline.value ||
      !session.tokens ||
      checkExpiry() ||
      busy.value ||
      !ready.value ||
      disposed
    )
      return;
    offline.value = !navigator.onLine;
    if (offline.value) return;
    busy.value = true;
    reviews.value = [];
    interruptedDecision = {};
    message.value = "正在读取 Microsoft To Do…";
    let latest: { workspace: Workspace; sync: SyncState } | undefined;
    try {
      await writing;
      if (saveState.value !== "已保存") throw Error("请先保存到本机");
      const version = revision;
      const snapshot: Workspace = JSON.parse(JSON.stringify(workspace));
      const next = structuredClone(state);
      const credentials = await session.tokens();
      if (disposed || offline.value || !navigator.onLine) {
        disconnected();
        return;
      }
      const validate = () => {
        if (
          disposed ||
          (!locked.value && (offline.value || !navigator.onLine)) ||
          revision !== version
        )
          throw Error("读取期间本机有修改，保留本机更改，稍后重试。");
        locked.value = true;
      };
      const checkpoint = async () => {
        validate();
        await store(snapshot, next);
        latest = structuredClone({ workspace: snapshot, sync: next });
      };
      const first = !state.lastSync || !state.bindings.inbox;
      const result = await syncMicrosoft(
        snapshot,
        next,
        account,
        credentials.graph,
        first ? "pull" : mode,
        checkpoint,
        validate,
        { ...choices, ...decision },
        credentials.organization,
        full,
        (text) => {
          message.value = text;
        },
      );
      reviews.value = result.reviews;
      choices = {};
      conflict.value = undefined;
      message.value =
        (first || mode === "pull"
          ? (full ? "已完整核对微软任务，本机共 " : "已读取微软任务，本机共 ") +
            snapshot.tasks.length +
            " 项"
          : "已与微软核对，写入 " + result.writes + " 项") +
        " · " +
        new Date().toLocaleTimeString();
      if (reviews.value.length)
        message.value +=
          "。有 " +
          reviews.value.length +
          " 项创建结果待核对，相关候选项和云端删除已暂缓";
      if (credentials.warning) message.value += "。" + credentials.warning;
      if (result.groupsPaused)
        message.value +=
          "。缺少分组同步记录，已保留本机分组并暂停分组和排序同步";
      if (!result.organizationAvailable) message.value += "。分组和排序未同步";
      else if (result.pendingGroups) message.value += "。分组仍有待处理项";
      if (!result.dayAvailable) message.value += "。我的一天未同步";
      else if (result.pendingDay) message.value += "。我的一天仍有待处理项";
      if (
        (result.organizationAvailable && !result.layoutChecked) ||
        (result.dayAvailable && !result.daysChecked)
      )
        message.value += "。分组和我的一天按需核对";
    } catch (e) {
      if (
        !navigator.onLine ||
        (typeof e === "string" &&
          /^(读取微软任务时网络中断|无法连接微软登录服务|连接微软登录服务超时)/.test(
            e,
          ))
      )
        disconnected();
      if (e instanceof FieldConflict) {
        interruptedDecision = decision;
        conflict.value = e.detail;
      }
      message.value = e instanceof Error ? e.message : String(e);
    } finally {
      if (latest && !disposed) {
        hydrating = true;
        try {
          Object.assign(workspace, latest.workspace);
          state = latest.sync;
        } finally {
          hydrating = false;
        }
      }
      needsReview.value = !!(state.pending || state.unconfirmed?.length);
      if (state.pending) {
        reviews.value = [];
        message.value += "。创建结果待核对，请先重新读取微软数据。";
      }
      locked.value = false;
      busy.value = false;
    }
  }
  function resolveConflict(side: "local" | "remote") {
    if (!conflict.value || busy.value) return;
    choices[conflict.value.key] = side;
    conflict.value = undefined;
    void sync("upload", false, interruptedDecision);
  }
  watch(
    workspace,
    () => {
      void save();
    },
    { deep: true, flush: "sync" },
  );
  const task = computed(() =>
    workspace.tasks.find((t) => t.id === selected.value),
  );
  function addTask(title: string) {
    if (!title.trim()) return;
    const list = workspace.lists.some((l) => l.id === active.value)
      ? active.value
      : "inbox";
    const item: Task = {
      id: crypto.randomUUID(),
      listId: list,
      title: title.trim(),
      completed: false,
      important: active.value === "important",
      myDay: active.value === "myday" ? today() : "",
      due: "",
      reminder: "",
      repeat: "",
      note: "",
      steps: [],
      attachments: [],
      categories: [],
      createdAt: new Date().toISOString(),
      completedAt: "",
      order: workspace.settings.newOnTop ? -Date.now() : Date.now(),
    };
    workspace.tasks.push(item);
    return item;
  }
  function toggle(t: Task) {
    t.completed = !t.completed;
    t.status = t.completed ? "completed" : "notStarted";
    t.completedAt = t.completed ? new Date().toISOString() : "";
    if (t.completed && workspace.settings.sound) {
      try {
        const ctx = new AudioContext(),
          osc = ctx.createOscillator(),
          gain = ctx.createGain();
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.frequency.setValueAtTime(660, ctx.currentTime);
        osc.frequency.setValueAtTime(880, ctx.currentTime + 0.08);
        gain.gain.setValueAtTime(0.04, ctx.currentTime);
        gain.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + 0.2);
        osc.start();
        osc.stop(ctx.currentTime + 0.22);
        osc.onended = () => {
          void ctx.close();
        };
      } catch {}
    }
    if (t.completed && t.repeat && account === "local") {
      const next = JSON.parse(JSON.stringify(t)) as Task;
      next.id = crypto.randomUUID();
      next.completed = false;
      next.status = "notStarted";
      next.completedAt = "";
      next.myDay = "";
      delete next.myDayPostponed;
      next.due = nextDue(
        t.due || today(),
        t.repeat,
        t.repeatEvery,
        t.repeatUnit,
      );
      if (t.reminder) {
        const original = new Date((t.due || today()) + "T12:00:00"),
          future = new Date(next.due + "T12:00:00"),
          reminder = new Date(t.reminder);
        reminder.setDate(
          reminder.getDate() +
            Math.round((future.getTime() - original.getTime()) / 86400000),
        );
        next.reminder = `${reminder.getFullYear()}-${String(reminder.getMonth() + 1).padStart(2, "0")}-${String(reminder.getDate()).padStart(2, "0")}T${String(reminder.getHours()).padStart(2, "0")}:${String(reminder.getMinutes()).padStart(2, "0")}`;
      }
      renewStepIds(next);
      next.steps = next.steps.map((s) => ({
        ...s,
        completed: false,
      }));
      next.repeat = t.repeat;
      t.repeat = "";
      workspace.tasks.push(next);
    }
  }
  function removeTask(id: string) {
    const at = workspace.tasks.findIndex((t) => t.id === id);
    if (at < 0) return;
    const old = workspace.tasks[at]!;
    workspace.tasks.splice(at, 1);
    selected.value = "";
    return () => workspace.tasks.splice(at, 0, old);
  }
  return {
    importHistory,
    reviews,
    needsReview,
    sync,
    busy,
    locked,
    automatic,
    offline,
    syncExpired,
    message,
    conflict,
    resolveConflict,
    toggleAutomatic,
    workspace,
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
  };
}
