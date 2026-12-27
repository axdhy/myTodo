<script setup lang="ts">
import {
  ref,
  computed,
  defineAsyncComponent,
  onMounted,
  onUnmounted,
} from "vue";
const panel = ref<HTMLElement>();
const viewportWidth = ref(window.innerWidth);
const widthKey = "myTodo.detail-width";
function readWidth() {
  try {
    const value = Number(localStorage.getItem(widthKey));
    return value >= 300 && value <= 720 ? value : 370;
  } catch {
    return 370;
  }
}
const detailWidth = ref(readWidth());
const resizing = ref(false);
const maximumWidth = ref(720);
let dragStart: { x: number; width: number; pointer: number } | null = null;
function measure() {
  viewportWidth.value = window.innerWidth;
  const sidebar =
    panel.value?.parentElement
      ?.querySelector(".sidebar")
      ?.getBoundingClientRect().width || 0;
  maximumWidth.value = Math.max(
    300,
    Math.min(
      720,
      window.innerWidth > 1100
        ? window.innerWidth - Math.max(sidebar, 290) - 320
        : window.innerWidth - 64,
    ),
  );
}
const renderedWidth = computed(() =>
  Math.max(300, Math.min(detailWidth.value, maximumWidth.value)),
);
function rememberWidth() {
  try {
    localStorage.setItem(widthKey, String(detailWidth.value));
  } catch {
    /* Storage may be disabled. */
  }
}
function startResize(event: PointerEvent) {
  if (event.button !== 0 || viewportWidth.value <= 760) return;
  measure();
  dragStart = {
    x: event.clientX,
    width: renderedWidth.value,
    pointer: event.pointerId,
  };
  (event.currentTarget as HTMLElement).setPointerCapture(event.pointerId);
  resizing.value = true;
  event.preventDefault();
}
function moveResize(event: PointerEvent) {
  if (!dragStart || event.pointerId !== dragStart.pointer) return;
  detailWidth.value = Math.max(
    300,
    Math.min(maximumWidth.value, dragStart.width + dragStart.x - event.clientX),
  );
}
function finishResize() {
  if (!dragStart) return;
  dragStart = null;
  resizing.value = false;
  rememberWidth();
}
function resizeKey(event: KeyboardEvent) {
  if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return;
  event.preventDefault();
  measure();
  detailWidth.value =
    event.key === "Home"
      ? 300
      : event.key === "End"
        ? maximumWidth.value
        : Math.max(
            300,
            Math.min(
              maximumWidth.value,
              renderedWidth.value + (event.key === "ArrowLeft" ? 20 : -20),
            ),
          );
  rememberWidth();
}
function resetWidth() {
  detailWidth.value = 370;
  rememberWidth();
}
onMounted(() => {
  measure();
  window.addEventListener("resize", measure);
});
onUnmounted(() => {
  window.removeEventListener("resize", measure);
});
const NoteEditor = defineAsyncComponent(() => import("./NoteEditor.vue"));
import {
  X,
  Plus,
  Sun,
  Ellipsis,
  Paperclip,
  Trash2,
  Star,
  Check,
} from "lucide-vue-next";
import type { Task, TodoList, TaskStatus } from "../types/todo";
import TaskSteps from "./TaskSteps.vue";
import RecurrenceEditor from "./RecurrenceEditor.vue";
import RepeatMenu from "./RepeatMenu.vue";
import TaskDates from "./TaskDates.vue";
import AnchoredPopup from "./AnchoredPopup.vue";
const more = ref<HTMLElement>();
import GraphTaskInfo from "./GraphTaskInfo.vue";
import {
  recurrenceForTask,
  recurrenceSummary,
  displayTime,
} from "../utils/graphFields";
const effectiveRecurrence = computed(() => recurrenceForTask(props.task));
function applyRule(value: Record<string, unknown> | null) {
  props.task.recurrence = value;
  props.task.repeat = "";
}
const props = defineProps<{
  task: Task;
  canMove: boolean;
  destinations: TodoList[];
  dayKind: "manual" | "due" | "";
}>();
const emit = defineEmits<{
  send: [target: string, copy: boolean];
  close: [];
  toggle: [];
  toggleDay: [];
  remove: [];
  error: [message: string];
  promoteStep: [id: string];
}>();
const orphanNotes = computed(() =>
  Object.entries(props.task.stepNotes || {}).filter(
    ([id]) => !props.task.steps.some((step) => step.id === id),
  ),
);
function setStepNote(id: string, content: string) {
  props.task.stepNotes ||= {};
  if (content) props.task.stepNotes[id] = content;
  else delete props.task.stepNotes[id];
}
function linkNote(oldId: string, event: Event) {
  const select = event.target as HTMLSelectElement;
  const id = select.value;
  if (!props.task.steps.some((step) => step.id === id)) return;
  const note = props.task.stepNotes?.[oldId];
  if (note === undefined) return;
  const existing = props.task.stepNotes?.[id] || "";
  setStepNote(id, existing ? existing + "\n\n" + note : note);
  delete props.task.stepNotes![oldId];
  select.value = "";
}
const newStep = ref(""),
  fileInput = ref<HTMLInputElement>(),
  uploading = ref(false);
function changeStatus(event: Event) {
  const status = (event.target as HTMLSelectElement).value as TaskStatus;
  if ((status === "completed") !== props.task.completed) emit("toggle");
  props.task.status = status;
}
function changeImportance(event: Event) {
  const importance = (event.target as HTMLSelectElement).value as
    "low" | "normal" | "high";
  props.task.importance = importance;
  props.task.important = importance === "high";
}
function addStep() {
  if (newStep.value.trim()) {
    props.task.steps.push({
      id: crypto.randomUUID(),
      title: newStep.value.trim(),
      completed: false,
      createdAt: new Date().toISOString(),
    });
    newStep.value = "";
  }
}
async function upload(event: Event) {
  const file = (event.target as HTMLInputElement).files?.[0];
  if (!file) return;
  uploading.value = true;
  const target = props.task;
  try {
    const dataUrl = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(reader.error);
      reader.onload = () => resolve(String(reader.result));
      reader.readAsDataURL(file);
    });
    target.attachments.push({
      id: crypto.randomUUID(),
      dataUrl,
      name: file.name,
      size: file.size,
      contentType: file.type,
      lastModifiedAt: new Date(file.lastModified).toISOString(),
    });
  } catch (e) {
    emit("error", String(e));
  } finally {
    uploading.value = false;
  }
}
</script>
<template>
  <aside
    ref="panel"
    class="detail-panel"
    :class="{ resizing }"
    aria-label="任务详情"
    :style="viewportWidth > 760 ? { width: renderedWidth + 'px' } : undefined"
  >
    <div
      v-if="viewportWidth > 760"
      class="detail-resize-handle"
      role="separator"
      tabindex="0"
      aria-label="调整任务详情宽度"
      aria-orientation="vertical"
      :aria-valuenow="renderedWidth"
      :aria-valuemin="300"
      :aria-valuemax="maximumWidth"
      title="拖拽调整宽度；双击恢复默认；左右方向键微调"
      @pointerdown="startResize"
      @pointermove="moveResize"
      @pointerup="finishResize"
      @pointercancel="finishResize"
      @lostpointercapture="finishResize"
      @keydown="resizeKey"
      @dblclick="resetWidth"
    />
    <div class="detail-top">
      <span>任务详情</span
      ><button class="icon-button" aria-label="关闭详情" @click="emit('close')">
        <X :size="19" />
      </button>
    </div>
    <div class="detail-scroll">
      <section class="detail-card">
        <div class="detail-title">
          <button
            class="completion"
            :class="{ checked: task.completed }"
            aria-label="切换完成"
            @click="emit('toggle')"
          >
            <Check v-if="task.completed" :size="14" /></button
          ><textarea
            v-model="task.title"
            aria-label="任务标题"
            rows="1"
          /><button
            class="icon-button"
            :class="{ starred: task.important }"
            aria-label="切换重要"
            @click="task.important = !task.important"
          >
            <Star :size="19" :fill="task.important ? 'currentColor' : 'none'" />
          </button>
        </div>
        <TaskSteps
          :steps="task.steps"
          :notes="task.stepNotes"
          @note="setStepNote"
          @promote="emit('promoteStep', $event)"
        />
        <form class="step-row add-step" @submit.prevent="addStep">
          <Plus :size="18" /><input
            v-model="newStep"
            placeholder="添加步骤"
            aria-label="添加步骤"
          /><button v-if="newStep" type="submit">添加</button>
        </form>
      </section>
      <h3 class="task-description-heading">任务总描述</h3>
      <NoteEditor v-model="task.note" />
      <button
        class="detail-card detail-action"
        :class="{ accent: !!dayKind }"
        :aria-pressed="!!dayKind"
        @click="emit('toggleDay')"
      >
        <Sun :size="20" />{{
          dayKind === "due"
            ? "今天到期，自动显示在“我的一天” · 移除"
            : dayKind
              ? "从“我的一天”移除"
              : "添加到“我的一天”"
        }}
      </button>
      <section class="detail-card date-fields">
        <label
          ><span>状态</span
          ><select
            aria-label="任务状态"
            :value="
              task.status && (task.status === 'completed') === task.completed
                ? task.status
                : task.completed
                  ? 'completed'
                  : 'notStarted'
            "
            @change="changeStatus"
          >
            <option value="notStarted">未开始</option>
            <option value="inProgress">进行中</option>
            <option value="completed">已完成</option>
            <option value="waitingOnOthers">等待他人</option>
            <option value="deferred">已推迟</option>
          </select></label
        >
        <label
          ><span>重要程度</span
          ><select
            aria-label="重要程度"
            :value="
              task.importance && (task.importance === 'high') === task.important
                ? task.importance
                : task.important
                  ? 'high'
                  : 'normal'
            "
            @change="changeImportance"
          >
            <option value="low">低</option>
            <option value="normal">普通</option>
            <option value="high">高</option>
          </select></label
        >
        <TaskDates :key="task.id" :task="task" />
        <RepeatMenu :task="task" />
      </section>
      <RecurrenceEditor
        :model-value="effectiveRecurrence"
        :start="
          task.due || task.start?.slice(0, 10) || task.createdAt.slice(0, 10)
        "
        @update:model-value="applyRule"
      />
      <p v-if="effectiveRecurrence" class="graph-summary">
        {{ recurrenceSummary(effectiveRecurrence) }}
      </p>
      <section class="detail-card date-fields">
        <label
          ><span>＃</span><span>类别</span
          ><input
            :value="task.categories.join(', ')"
            placeholder="逗号分隔"
            aria-label="类别"
            @change="
              task.categories = ($event.target as HTMLInputElement).value
                .split(',')
                .map((s) => s.trim())
                .filter(Boolean)
            "
        /></label>
      </section>
      <section class="detail-card">
        <a
          v-for="file in task.attachments"
          :key="file.id"
          class="file-row"
          :title="`${file.contentType || '文件'} · ${displayTime(file.lastModifiedAt)}`"
          :href="file.dataUrl"
          :download="file.name"
          ><span class="graph-filetype">{{
            file.contentType?.startsWith("image/")
              ? "图"
              : file.contentType?.includes("pdf")
                ? "PDF"
                : file.name.split(".").at(-1)?.toUpperCase().slice(0, 4) ||
                  "文件"
          }}</span
          ><span
            >{{ file.name
            }}<small>{{ Math.ceil(file.size / 1024) }} KB</small></span
          ><button
            class="icon-button"
            aria-label="移除附件"
            @click.prevent="
              task.attachments.splice(task.attachments.indexOf(file), 1)
            "
          >
            <X :size="15" /></button></a
        ><button
          class="detail-action"
          :disabled="uploading"
          @click="fileInput?.click()"
        >
          <Paperclip :size="19" />{{ uploading ? "正在添加…" : "添加文件"
          }}<span class="muted">最多 25 MB</span></button
        ><input ref="fileInput" hidden type="file" @change="upload" />
      </section>
      <section v-if="orphanNotes.length" class="detail-card orphan-step-notes">
        <h3>未关联的步骤备注（{{ orphanNotes.length }}）</h3>
        <p>
          原步骤已不存在，备注仍被保留。请选择要关联的步骤；该步骤已有备注时会追加内容。
        </p>
        <div v-for="([id, content], index) in orphanNotes" :key="id">
          <textarea
            :value="content"
            :aria-label="`未关联备注 ${index + 1}`"
            maxlength="50000"
            rows="3"
            @input="
              setStepNote(id, ($event.target as HTMLTextAreaElement).value)
            "
          />
          <select
            :aria-label="`关联备注 ${index + 1} 到步骤`"
            value=""
            @change="linkNote(id, $event)"
          >
            <option value="" disabled>选择对应步骤</option>
            <option v-for="step in task.steps" :key="step.id" :value="step.id">
              {{ step.title }}
            </option>
          </select>
        </div>
      </section>
      <details class="detail-card task-advanced">
        <summary>更多任务信息</summary>
        <GraphTaskInfo :task="task" />
      </details>
    </div>
    <footer class="detail-footer">
      <button
        class="icon-button"
        aria-label="更多任务操作"
        title="更多"
        :aria-expanded="!!more"
        @click="more = $event.currentTarget as HTMLElement"
      >
        <Ellipsis :size="20" />
      </button>
      <Teleport to=".app-shell" v-if="more">
        <div class="menu-dismiss" @click="more = undefined"></div>
        <AnchoredPopup
          label="更多任务操作"
          :anchor="more"
          @close="more = undefined"
        >
          <label
            v-for="action in canMove ? ['移动到', '复制到'] : ['复制到']"
            :key="action"
            class="menu-group"
          >
            {{ action }}
            <select
              :aria-label="action + '列表'"
              value=""
              @change="
                emit(
                  'send',
                  ($event.target as HTMLSelectElement).value,
                  action === '复制到',
                );
                more = undefined;
              "
            >
              <option disabled value="">选择列表</option>
              <option
                v-for="list in destinations"
                :key="list.id"
                :value="list.id"
                :disabled="action === '移动到' && task.listId === list.id"
              >
                {{ list.name }}
              </option>
            </select></label
          >
        </AnchoredPopup></Teleport
      >
      <small
        >创建于
        {{ new Date(task.createdAt).toLocaleDateString("zh-CN") }}</small
      ><button
        class="icon-button danger"
        aria-label="删除任务"
        @click="emit('remove')"
      >
        <Trash2 :size="18" />
      </button>
    </footer>
  </aside>
</template>
