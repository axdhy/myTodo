<script setup lang="ts">
import type { Task } from "../types/todo";
import { displayTime } from "../utils/graphFields";
defineProps<{ task: Task }>();
</script>
<template>
  <section class="detail-card graph-information">
    <h3>时间记录</h3>
    <dl>
      <dt>创建于</dt>
      <dd>{{ displayTime(task.createdAt) }}</dd>
      <template v-if="task.completedAt"
        ><dt>{{ task.completed ? "完成于" : "上次完成于" }}</dt>
        <dd>{{ displayTime(task.completedAt) }}</dd></template
      >
    </dl>
  </section>
</template>
