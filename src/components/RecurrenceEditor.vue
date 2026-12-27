<script setup lang="ts">
import { reactive, ref, watch, computed } from "vue";
import { recurrenceDraft, buildRecurrence } from "../utils/graphFields";
const props = defineProps<{
  modelValue?: Record<string, unknown> | null;
  start: string;
}>();
const emit = defineEmits<{
  "update:modelValue": [value: Record<string, unknown> | null];
}>();
const draft = reactive(recurrenceDraft(props.modelValue, props.start)),
  error = ref("");
watch(
  () => props.modelValue,
  (value) => Object.assign(draft, recurrenceDraft(value, props.start)),
  { deep: true },
);
watch(
  () => props.start,
  (start) => {
    if (!props.modelValue) {
      const defaults = recurrenceDraft(null, start);
      Object.assign(draft, {
        start,
        day: defaults.day,
        month: defaults.month,
        days: defaults.days,
      });
    }
  },
);
const days = [
  ["monday", "一"],
  ["tuesday", "二"],
  ["wednesday", "三"],
  ["thursday", "四"],
  ["friday", "五"],
  ["saturday", "六"],
  ["sunday", "日"],
];
const relative = computed(() => draft.type.startsWith("relative"));
function apply() {
  try {
    emit("update:modelValue", buildRecurrence(draft, props.modelValue));
    error.value = "";
  } catch (e) {
    error.value = (e as Error).message;
  }
}
</script>
<template>
  <details class="graph-advanced">
    <summary>高级重复规则</summary>

    <div class="graph-form">
      <label
        >频率<select v-model="draft.type" aria-label="高级重复频率">
          <option value="daily">每天</option>
          <option value="weekly">每周</option>
          <option value="absoluteMonthly">每月固定日期</option>
          <option value="relativeMonthly">每月相对星期</option>
          <option value="absoluteYearly">每年固定日期</option>
          <option value="relativeYearly">每年相对星期</option>
        </select></label
      >
      <label
        >间隔<input
          v-model.number="draft.interval"
          type="number"
          min="1"
          max="999"
          aria-label="高级重复间隔"
      /></label>
      <label v-if="draft.type.endsWith('Yearly')"
        >月份<input
          v-model.number="draft.month"
          type="number"
          min="1"
          max="12"
          aria-label="重复月份"
      /></label>
      <label v-if="draft.type.startsWith('absolute')"
        >每月几日<input
          v-model.number="draft.day"
          type="number"
          min="1"
          max="31"
          aria-label="重复日期"
      /></label>
      <label v-if="relative"
        >序号<select v-model="draft.index" aria-label="相对重复序号">
          <option value="first">第一个</option>
          <option value="second">第二个</option>
          <option value="third">第三个</option>
          <option value="fourth">第四个</option>
          <option value="last">最后一个</option>
        </select></label
      >
      <fieldset
        v-if="draft.type === 'weekly' || relative"
        class="graph-weekdays"
      >
        <legend>星期</legend>
        <label v-for="day in days" :key="day[0]"
          ><input v-model="draft.days" type="checkbox" :value="day[0]" />{{
            day[1]
          }}</label
        >
      </fieldset>
      <label
        >结束范围<select v-model="draft.range" aria-label="重复结束范围">
          <option value="noEnd">无结束日期</option>
          <option value="endDate">截止到某日</option>
          <option value="numbered">指定次数</option>
        </select></label
      >
      <label v-if="draft.range === 'endDate'"
        >结束日期<input
          v-model="draft.end"
          type="date"
          aria-label="重复结束日期"
      /></label>
      <label v-if="draft.range === 'numbered'"
        >次数<input
          v-model.number="draft.count"
          type="number"
          min="1"
          max="999"
          aria-label="重复次数"
      /></label>
    </div>
    <p v-if="error" role="alert">{{ error }}</p>
    <div class="graph-actions">
      <button type="button" @click="apply">应用规则</button
      ><button type="button" @click="emit('update:modelValue', null)">
        取消重复
      </button>
    </div>
  </details>
</template>
