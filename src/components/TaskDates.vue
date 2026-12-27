<script setup lang="ts">
import { computed, ref } from "vue";
import {
  CalendarDays,
  CalendarPlus,
  CalendarRange,
  Bell,
  ChevronUp,
  ChevronDown,
} from "lucide-vue-next";
import type { Task } from "../types/todo";
import AnchoredPopup from "./AnchoredPopup.vue";
const props = defineProps<{ task: Task }>();
type Field = "start" | "due" | "reminder";
const calendar = ref(false),
  draft = ref(""),
  time = ref("09:00"),
  later = ref("");
const anchor = ref<HTMLElement>(),
  field = ref<Field>("due"),
  month = ref(new Date()),
  today = ref(new Date());
const iso = (date: Date) =>
  [
    date.getFullYear(),
    String(date.getMonth() + 1).padStart(2, "0"),
    String(date.getDate()).padStart(2, "0"),
  ].join("-");
const start = computed(() => props.task.start?.slice(0, 10) || "");
const selected = computed(() =>
  field.value === "start"
    ? start.value
    : props.task[field.value]?.slice(0, 10) || "",
);
function open(key: Field, el?: HTMLElement) {
  field.value = key;
  if (el) anchor.value = el;
  today.value = new Date();
  calendar.value = false;
  const hour = today.value.getHours() + 4;
  later.value = hour < 24 ? String(hour).padStart(2, "0") + ":00" : "23:00";
  time.value =
    props.task.reminder?.slice(11, 16) ||
    (today.value.getHours() === 23 ? "09:00" : later.value);
  draft.value =
    selected.value ||
    (invalid(iso(today.value))
      ? key === "start"
        ? props.task.due
        : start.value
      : iso(today.value));
  if (key === "reminder" && !selected.value && today.value.getHours() === 23)
    draft.value = offset(1);
  month.value = new Date(draft.value.slice(0, 7) + "-01T12:00");
}
const shortcuts = computed(() =>
  [0, 1, 8 - (today.value.getDay() || 7)]
    .map((n, i) => {
      const day = offset(n),
        reminder = field.value === "reminder",
        clock = i ? "09:00" : later.value;
      const week = new Date(day + "T12:00").toLocaleDateString("zh-CN", {
        weekday: "short",
      });
      return {
        day,
        clock,
        label: [reminder ? "今日晚些时候" : "今天", "明天", "下周"][i],
        hint: reminder ? (i ? week + "，" : "") + clock : week,
        icon: [CalendarDays, CalendarPlus, CalendarRange][i],
      };
    })
    .filter(
      (_, i) => field.value !== "reminder" || i || today.value.getHours() < 23,
    ),
);
function offset(n: number) {
  const d = new Date(today.value);
  d.setDate(d.getDate() + n);
  return iso(d);
}
function shift(n: number) {
  month.value = new Date(
    month.value.getFullYear(),
    month.value.getMonth() + n,
    1,
  );
}
const dates = computed(() =>
  Array.from({ length: 42 }, (_, i) => {
    const d = new Date(month.value);
    d.setDate(1 + i - ((d.getDay() + 6) % 7));
    return iso(d);
  }),
);
function invalid(day: string) {
  if (field.value === "reminder") return false;
  return field.value === "start"
    ? !!props.task.due && day > props.task.due
    : !!start.value && day < start.value;
}
function choose(day: string, clock = time.value) {
  if (day && invalid(day)) return;
  if (field.value === "reminder")
    props.task.reminder = day ? day + "T" + clock : "";
  else if (field.value === "start") {
    if (day !== start.value) props.task.start = day ? day + "T00:00" : "";
  } else props.task.due = day;
  anchor.value = undefined;
}
</script>
<template>
  <button
    class="remind"
    aria-label="提醒我"
    @click="open('reminder', $event.currentTarget as HTMLElement)"
  >
    <Bell :size="19" />{{ task.reminder?.replace("T", " ") || "提醒我" }}
  </button>
  <div class="dates">
    <CalendarDays :size="19" />
    <button
      @click="open('start', $event.currentTarget as HTMLElement)"
      aria-label="开始日期"
    >
      {{ start || "开始日期" }}</button
    >至
    <button
      @click="open('due', $event.currentTarget as HTMLElement)"
      aria-label="截止日期"
    >
      {{ task.due || "截止日期" }}
    </button>
  </div>
  <Teleport to=".app-shell" v-if="anchor">
    <div class="menu-dismiss" @click="anchor = undefined"></div>
    <AnchoredPopup
      centered
      :class="{ compact: !calendar && field !== 'reminder' }"
      :label="
        field === 'start' ? '开始日期' : field === 'due' ? '截止日期' : '提醒我'
      "
      :anchor="anchor"
      @close="anchor = undefined"
    >
      <div :class="{ picker: true, calendar }">
        <div v-if="!calendar" class="shortcuts">
          <h3 class="popup-heading">
            {{
              field === "start"
                ? "开始日期"
                : field === "due"
                  ? "截止日期"
                  : "提醒我"
            }}
          </h3>
          <button
            v-for="item in shortcuts"
            :key="item.day"
            :disabled="invalid(item.day)"
            @click="choose(item.day, item.clock)"
          >
            <component
              :is="field === 'reminder' ? Bell : item.icon"
              :size="16"
            />{{ item.label }}<span>{{ item.hint }}</span>
          </button>
          <button class="custom-date" @click="calendar = true">
            <CalendarDays :size="16" />{{
              field === "reminder" ? "选择日期和时间" : "选择日期"
            }}
          </button>
          <button v-if="selected" @click="choose('')">
            清除{{
              field === "reminder"
                ? "提醒"
                : field === "start"
                  ? "开始日期"
                  : "截止日期"
            }}
          </button>
        </div>
        <template v-else>
          <div class="month">
            {{ month.getFullYear() }}年{{ month.getMonth() + 1 }}月<button
              aria-label="上个月"
              @click="shift(-1)"
            >
              <ChevronUp :size="16" /></button
            ><button aria-label="下个月" @click="shift(1)">
              <ChevronDown :size="16" />
            </button>
          </div>
          <div class="days">
            <span v-for="d in '一二三四五六日'" :key="d">{{ d }}</span>
            <button
              v-for="day in dates"
              :key="day"
              :aria-label="day"
              :aria-pressed="day === draft"
              :disabled="invalid(day)"
              :class="{
                outside: day.slice(0, 7) !== iso(month).slice(0, 7),
                now: day === iso(today),
                range:
                  field !== 'reminder' &&
                  start &&
                  day > start &&
                  day < task.due,
              }"
              @click="draft = day"
            >
              {{ Number(day.slice(-2)) }}
            </button>
          </div>
          <input
            v-if="field === 'reminder'"
            type="time"
            aria-label="提醒时间"
            v-model="time"
          />
          <div class="actions">
            <button @click="anchor = undefined">取消</button
            ><button
              :disabled="invalid(draft) || (field === 'reminder' && !time)"
              @click="choose(draft)"
            >
              保存
            </button>
          </div>
        </template>
      </div></AnchoredPopup
    ></Teleport
  >
</template>
<style scoped>
.dates,
.actions,
.month {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 4px;
}
.dates {
  min-height: 46px;
  color: var(--muted);
  flex-wrap: wrap;
}
.dates button,
.picker button {
  flex: 1;
  min-height: 32px;
  border-radius: 4px;
  font-size: 13px;
}
.dates button:hover,
.picker button:enabled:hover,
.range {
  background: color-mix(in srgb, var(--accent, #536cba) 12%, var(--surface));
}

.now {
  color: var(--accent, #536cba);
  font-weight: 600;
  box-shadow: inset 0 -2px var(--accent, #536cba);
}
.month button {
  flex: 0 0 34px;
}
.month,
.actions {
  margin-bottom: 6px;
}
.days {
  display: grid;
  grid-template-columns: repeat(7, 1fr);
  text-align: center;
  margin-bottom: 6px;
}
.days span,
.outside {
  color: var(--muted);
  font-size: 12px;
}
.picker button:disabled {
  opacity: 0.32;
  cursor: default;
}
.days button[aria-pressed="true"]:enabled {
  background: var(--accent, #536cba);
  color: white;
}
.remind,
.shortcuts button {
  display: flex;
  align-items: center;
  width: 100%;
  gap: 12px;
  min-height: 46px;
  padding: 0 10px;
}
.remind {
  padding-left: 0;
  color: var(--muted);
  border-bottom: 1px solid var(--line);
}
.shortcuts span {
  margin-left: auto;
  color: var(--muted);
}
.shortcuts button {
  min-height: 38px;
  padding: 0 16px;
  border-radius: 0;
  font-size: 14px;
}
.shortcuts .custom-date {
  margin-top: 6px;
  min-height: 44px;
  border-top: 1px solid var(--line);
}
.month {
  padding-left: 10px;
  font-size: 17px;
}
.month button:first-child {
  margin-left: auto;
}
.actions button,
.picker input {
  border: 1px solid var(--line);
  border-radius: 4px;
}
.picker input {
  background: var(--surface);
  width: 100%;
  text-align: center;
  margin-bottom: 10px;
  padding: 5px;
}
.actions button:last-child {
  background: var(--accent, #536cba);
  color: white;
}
</style>
