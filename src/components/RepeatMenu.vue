<script setup lang="ts">
import { ref } from "vue";
import {
  Repeat2,
  CalendarDays,
  CalendarRange,
  CalendarClock,
  CalendarCheck,
  Calendar,
  Settings2,
} from "lucide-vue-next";
import AnchoredPopup from "./AnchoredPopup.vue";
import type { Task, Repeat } from "../types/todo";
const props = defineProps<{ task: Task }>();
const anchor = ref<HTMLElement>(),
  custom = ref(false),
  interval = ref(1),
  unit = ref<NonNullable<Task["repeatUnit"]>>("day");
const choices = {
  daily: ["每天", CalendarDays],
  weekdays: ["工作日", CalendarCheck],
  weekly: ["每周", CalendarRange],
  monthly: ["每月", Calendar],
  yearly: ["每年", CalendarClock],
  custom: ["自定义", Settings2],
} as const;
function open(event: MouseEvent) {
  custom.value = false;
  interval.value = props.task.repeatEvery || 1;
  unit.value = props.task.repeatUnit || "day";
  anchor.value = event.currentTarget as HTMLElement;
}
function save(value: Repeat) {
  if (value === "custom") {
    props.task.repeatEvery = interval.value;
    props.task.repeatUnit = unit.value;
  }
  props.task.repeat = value;
  props.task.recurrence = undefined;
  anchor.value = undefined;
}
</script>
<template>
  <button
    class="trigger"
    aria-label="重复"
    :aria-expanded="!!anchor"
    @click="open"
  >
    <Repeat2 :size="19" />{{
      task.recurrence ? "重复" : task.repeat ? choices[task.repeat][0] : "重复"
    }}
  </button>
  <Teleport to=".app-shell" v-if="anchor">
    <div class="menu-dismiss" @click="anchor = undefined"></div>
    <AnchoredPopup
      centered
      :class="{ compact: !custom }"
      label="重复"
      :anchor="anchor"
      @close="anchor = undefined"
    >
      <template v-if="!custom">
        <h3 class="popup-heading">重复</h3>
        <button
          v-for="([label, icon], key) in choices"
          :key="key"
          @click="key === 'custom' ? (custom = true) : save(key)"
        >
          <component :is="icon" :size="16" />{{ label }}
        </button>
        <button v-if="task.repeat || task.recurrence" @click="save('')">
          取消重复
        </button>
      </template>
      <form v-else @submit.prevent="save('custom')">
        <strong>重复周期</strong>
        <div>
          <input
            v-model.number="interval"
            type="number"
            required
            min="1"
            max="999"
            aria-label="重复间隔"
          />
          <select v-model="unit" aria-label="重复单位">
            <option value="day">天</option>
            <option value="week">周</option>
            <option value="month">月</option>
            <option value="year">年</option>
          </select>
        </div>
        <div>
          <button type="button" @click="anchor = undefined">取消</button
          ><button type="submit">保存</button>
        </div>
      </form></AnchoredPopup
    ></Teleport
  >
</template>
<style scoped>
.trigger {
  display: flex;
  align-items: center;
  gap: 12px;
  width: 100%;
  min-height: 46px;
  color: var(--muted);
  border-top: 1px solid var(--line);
}
form {
  padding: 6px;
}
form div {
  display: flex;
  gap: 6px;
  margin-top: 12px;
}
form div > * {
  flex: 1;
  min-width: 0;
  padding: 6px;
  border: 1px solid var(--line);
  border-radius: 4px;
}
form input,
form select {
  background: var(--surface);
}
form select {
  flex: 3;
}
form button[type="submit"] {
  background: var(--accent, #536cba);
  color: white;
}
</style>
