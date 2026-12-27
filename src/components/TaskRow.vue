<script setup lang="ts">
import {
  Star,
  Sun,
  CalendarDays,
  Repeat2,
  Paperclip,
  AlignLeft,
  Check,
  GripVertical,
} from "lucide-vue-next";
import type { Task } from "../types/todo";
import { today } from "../composables/useWorkspace";
defineProps<{
  task: Task;
  selected: boolean;
  listName?: string;
  bulkSelected?: boolean;
}>();
defineEmits<{
  open: [event: MouseEvent];
  toggle: [];
  star: [];
  context: [event: MouseEvent];
  drag: [id: string];
  drop: [id: string];
}>();
</script>
<template>
  <article
    class="task-row"
    :class="{ selected: selected || bulkSelected, done: task.completed }"
    draggable="true"
    @dragstart="$emit('drag', task.id)"
    @dragover.prevent
    @drop.stop="$emit('drop', task.id)"
    @contextmenu.prevent="$emit('context', $event)"
  >
    <GripVertical class="drag-handle" :size="14" /><button
      class="completion"
      :class="{ checked: task.completed }"
      :aria-label="task.completed ? '标记为未完成' : '标记为已完成'"
      @click="$emit('toggle')"
    >
      <Check v-if="task.completed" :size="14" />
    </button>
    <button class="task-content" @click="$emit('open', $event)">
      <span class="task-title">{{ task.title }}</span
      ><span
        v-if="
          listName ||
          task.steps.length ||
          task.due ||
          task.myDay === today() ||
          task.note ||
          task.attachments.length ||
          task.hasAttachments ||
          task.repeat ||
          task.recurrence
        "
        class="task-meta"
        ><span v-if="listName">{{ listName }}</span
        ><span v-if="task.myDay === today()"><Sun :size="12" /> 我的一天</span
        ><span v-if="task.steps.length"
          >{{ task.steps.filter((s) => s.completed).length }} /
          {{ task.steps.length }}</span
        ><span
          v-if="task.due"
          :class="{ overdue: task.due < today() && !task.completed }"
          ><CalendarDays :size="12" />{{
            task.due === today() ? "今天" : task.due
          }}<Repeat2 v-if="task.repeat || task.recurrence" :size="12" /></span
        ><Repeat2
          v-if="!task.due && (task.repeat || task.recurrence)"
          :size="12"
          aria-label="重复任务" /><AlignLeft
          v-if="task.note"
          :size="12" /><Paperclip
          v-if="task.attachments.length || task.hasAttachments"
          :size="12"
      /></span>
    </button>
    <button
      class="icon-button star-button"
      :class="{ starred: task.important }"
      :aria-label="task.important ? '取消重要' : '标记为重要'"
      @click="$emit('star')"
    >
      <Star :size="19" :fill="task.important ? 'currentColor' : 'none'" />
    </button>
  </article>
</template>
