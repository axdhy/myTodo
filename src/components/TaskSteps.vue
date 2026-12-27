<script setup lang="ts">
import { computed, onUnmounted, ref } from "vue";
import {
  Check,
  GripVertical,
  MoreHorizontal,
  ArrowUpRight,
  Trash2,
  MessageSquare,
} from "lucide-vue-next";
import type { Step } from "../types/todo";
import { orderedSteps } from "../utils/steps";
import AnchoredPopup from "./AnchoredPopup.vue";

const props = defineProps<{ steps: Step[]; notes?: Record<string, string> }>();
const emit = defineEmits<{
  promote: [id: string];
  note: [id: string, content: string];
}>();
const notesOpen = ref(new Set<string>());
const root = ref<HTMLElement>();
const preview = ref<string[] | null>(null);
const visibleSteps = computed(() =>
  preview.value ? orderedSteps(props.steps, preview.value) : props.steps,
);
const dragged = ref("");
const announcement = ref("");
const menuId = ref("");
const anchor = ref<HTMLElement>();
const menuStep = computed(() => props.steps.find((s) => s.id === menuId.value));
let pointer = -1;
let lastY = 0;
let frame = 0;
let captureTarget: HTMLElement | null = null;

function toggle(step: Step) {
  step.completed = !step.completed;
  step.checkedAt = step.completed ? new Date().toISOString() : undefined;
  menuId.value = "";
}
function openMenu(id: string, event: MouseEvent) {
  menuId.value = menuId.value === id ? "" : id;
  anchor.value = event.currentTarget as HTMLElement;
}
function positionPreview(y: number) {
  if (!dragged.value || !root.value) return;
  const rows = [
    ...root.value.querySelectorAll<HTMLElement>("[data-step-id]"),
  ].filter((el) => el.dataset.stepId !== dragged.value);
  const before = rows.find(
    (el) =>
      y <
      (el.offsetParent as HTMLElement).getBoundingClientRect().top +
        el.offsetTop +
        el.offsetHeight / 2,
  );
  const ids = visibleSteps.value
    .filter((s) => s.id !== dragged.value)
    .map((s) => s.id);
  ids.splice(
    before ? ids.indexOf(before.dataset.stepId!) : ids.length,
    0,
    dragged.value,
  );
  if (ids.every((id, index) => id === preview.value?.[index])) return;
  preview.value = ids;
  announcement.value = `第 ${ids.indexOf(dragged.value) + 1} 步，共 ${ids.length} 步`;
}
function autoScroll() {
  if (!dragged.value) return;
  const scroll = root.value?.closest<HTMLElement>(".detail-scroll");
  if (scroll) {
    const bounds = scroll.getBoundingClientRect();
    const delta =
      lastY < bounds.top + 44 ? -8 : lastY > bounds.bottom - 44 ? 8 : 0;
    if (delta) {
      scroll.scrollTop += delta;
      positionPreview(lastY);
    }
  }
  frame = requestAnimationFrame(autoScroll);
}
function start(event: PointerEvent, id: string) {
  if (event.button !== 0) return;
  event.preventDefault();
  event.stopPropagation();
  menuId.value = "";
  dragged.value = id;
  preview.value = props.steps.map((s) => s.id);
  pointer = event.pointerId;
  lastY = event.clientY;
  captureTarget = root.value!;
  captureTarget.focus();
  captureTarget.setPointerCapture(pointer);
  frame = requestAnimationFrame(autoScroll);
}
function move(event: PointerEvent) {
  if (event.pointerId !== pointer || !dragged.value) return;
  lastY = event.clientY;
  positionPreview(lastY);
}
function finish(commit: boolean) {
  if (!dragged.value) return;
  if (commit && preview.value)
    props.steps.splice(
      0,
      props.steps.length,
      ...orderedSteps(props.steps, preview.value),
    );
  dragged.value = "";
  preview.value = null;
  cancelAnimationFrame(frame);
  if (captureTarget?.hasPointerCapture(pointer))
    captureTarget.releasePointerCapture(pointer);
  pointer = -1;
  captureTarget = null;
  if (!commit) announcement.value = "已取消步骤排序";
}
function reorder(id: string, delta: number) {
  const index = props.steps.findIndex((s) => s.id === id);
  const to = index + delta;
  if (index < 0 || to < 0 || to >= props.steps.length) return;
  const [step] = props.steps.splice(index, 1);
  props.steps.splice(to, 0, step!);
  announcement.value = `已移到第 ${to + 1} 步`;
}
function keydown(event: KeyboardEvent, id: string) {
  if (event.key === "ArrowUp" || event.key === "ArrowDown") {
    event.preventDefault();
    event.stopPropagation();
    reorder(id, event.key === "ArrowUp" ? -1 : 1);
  }
}
function escape(event: KeyboardEvent) {
  if (event.key === "Escape" && (dragged.value || menuId.value)) {
    event.preventDefault();
    event.stopPropagation();
    if (dragged.value) finish(false);
    menuId.value = "";
  }
}
onUnmounted(() => {
  cancelAnimationFrame(frame);
});
</script>

<template>
  <div
    ref="root"
    class="task-steps"
    :class="{ 'sorting-steps': dragged }"
    tabindex="-1"
    @keydown="escape"
    @pointermove="move"
    @pointerup="finish(true)"
    @pointercancel="finish(false)"
    @lostpointercapture="finish(false)"
  >
    <TransitionGroup name="step-sort" tag="div" class="step-sort-list">
      <div
        v-for="(step, index) in visibleSteps"
        :key="step.id"
        class="step-row editable-step"
        :class="{
          'step-dragging': dragged === step.id,
          'step-completed': step.completed,
        }"
        :data-step-id="step.id"
      >
        <button
          type="button"
          class="step-grip"
          :aria-label="`调整第 ${index + 1} 步顺序`"
          title="拖拽排序；上下方向键微调"
          @pointerdown="start($event, step.id)"
          @keydown="keydown($event, step.id)"
        >
          <GripVertical :size="14" />
        </button>
        <span class="step-number" aria-hidden="true" :data-number="index + 1" />
        <input
          type="checkbox"
          :checked="step.completed"
          :aria-label="`完成第 ${index + 1} 步`"
          @change="toggle(step)"
        />
        <input v-model="step.title" :aria-label="`第 ${index + 1} 步名称`" />
        <button
          type="button"
          class="icon-button step-note-button"
          :class="{ accent: !!notes?.[step.id] }"
          :aria-label="`第 ${index + 1} 步备注`"
          :aria-expanded="notesOpen.has(step.id)"
          :title="notes?.[step.id] ? '查看或编辑步骤备注' : '添加步骤备注'"
          @click="
            notesOpen.has(step.id)
              ? notesOpen.delete(step.id)
              : notesOpen.add(step.id)
          "
        >
          <MessageSquare :size="15" />
        </button>
        <button
          type="button"
          class="icon-button step-menu-button"
          :aria-label="`第 ${index + 1} 步选项`"
          aria-haspopup="dialog"
          :aria-expanded="menuId === step.id"
          @click="openMenu(step.id, $event)"
        >
          <MoreHorizontal :size="18" />
        </button>
        <div v-if="notesOpen.has(step.id)" class="step-note-editor">
          <textarea
            :value="notes?.[step.id] || ''"
            :aria-label="`第 ${index + 1} 步备注内容`"
            placeholder="记录这一步的说明、结果或链接…"
            rows="2"
            maxlength="50000"
            @input="
              emit(
                'note',
                step.id,
                ($event.target as HTMLTextAreaElement).value,
              )
            "
          />
        </div>
        <button
          v-else-if="notes?.[step.id]"
          type="button"
          class="step-note-preview"
          @click="notesOpen.add(step.id)"
        >
          {{ notes[step.id] }}
        </button>
      </div>
    </TransitionGroup>
    <span class="visually-hidden" role="status" aria-live="polite">{{
      announcement
    }}</span>
    <div v-if="menuStep" class="menu-dismiss" @click="menuId = ''" />
    <AnchoredPopup
      v-if="menuStep"
      :anchor="anchor"
      label="步骤操作"
      @close="menuId = ''"
    >
      <button @click="toggle(menuStep)">
        <Check :size="16" />{{
          menuStep.completed ? "标记为未完成" : "标记为已完成"
        }}
      </button>
      <button
        :disabled="!menuStep.title.trim()"
        @click="
          emit('promote', menuStep.id);
          menuId = '';
        "
      >
        <ArrowUpRight :size="16" />提升为任务
      </button>
      <button
        class="danger"
        @click="
          steps.splice(steps.indexOf(menuStep), 1);
          menuId = '';
        "
      >
        <Trash2 :size="16" />删除步骤
      </button>
    </AnchoredPopup>
  </div>
</template>
