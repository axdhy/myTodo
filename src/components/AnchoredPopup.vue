<script setup lang="ts">
import { nextTick, onMounted, onUnmounted, ref } from "vue";

const props = defineProps<{
  anchor?: HTMLElement;
  point?: { x: number; y: number };
  label: string;
  centered?: boolean;
}>();
const emit = defineEmits<{ close: [] }>();
const panel = ref<HTMLElement>();
const position = ref({
  left: "8px",
  top: "8px",
  visibility: "hidden" as "hidden" | "visible",
});
function place() {
  const element = panel.value;
  if (!element) return;
  const bounds = props.anchor?.getBoundingClientRect();
  const x =
    props.point?.x ??
    (bounds
      ? bounds.left +
        (props.centered ? (bounds.width - element.offsetWidth) / 2 : 0)
      : 8);
  const y = props.point?.y ?? bounds?.bottom ?? 8;
  const width = element.offsetWidth;
  const height = element.offsetHeight;
  const below = y + (props.point || props.centered ? 0 : 6);
  const above = (bounds?.top ?? y) - height - 6;
  position.value = {
    left: `${Math.max(8, Math.min(x, window.innerWidth - width - 8))}px`,
    top: `${Math.max(8, Math.min(below + height > window.innerHeight - 8 && above >= 8 ? above : below, window.innerHeight - height - 8))}px`,
    visibility: "visible",
  };
}
function keydown(event: KeyboardEvent) {
  if (event.key === "Escape") {
    event.preventDefault();
    event.stopPropagation();
    emit("close");
    props.anchor?.focus();
  }
  if (
    ["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key) &&
    !(
      event.target instanceof HTMLInputElement ||
      event.target instanceof HTMLSelectElement
    )
  ) {
    const buttons = Array.from(
      panel.value?.querySelectorAll<HTMLButtonElement>(
        "button:not(:disabled)",
      ) ?? [],
    );
    if (!buttons.length) return;
    event.preventDefault();
    const index = buttons.indexOf(document.activeElement as HTMLButtonElement);
    const next =
      event.key === "Home"
        ? 0
        : event.key === "End"
          ? buttons.length - 1
          : (index + (event.key === "ArrowUp" ? -1 : 1) + buttons.length) %
            buttons.length;
    buttons[next]?.focus();
  }
}
let observer: ResizeObserver;
onMounted(async () => {
  await nextTick();
  place();
  await nextTick();
  if (!panel.value) return;
  panel.value.focus({ preventScroll: true });
  observer = new ResizeObserver(() => {
    place();
    if (document.activeElement === document.body)
      panel.value?.focus({ preventScroll: true });
  });
  if (panel.value) observer.observe(panel.value);
  if (props.anchor) observer.observe(props.anchor);
  window.addEventListener("resize", place);
  window.addEventListener("scroll", place, true);
});
onUnmounted(() => {
  observer?.disconnect();
  window.removeEventListener("resize", place);
  window.removeEventListener("scroll", place, true);
});
</script>

<template>
  <section
    ref="panel"
    class="popup"
    :style="position"
    tabindex="-1"
    role="dialog"
    :aria-label="label"
    @keydown="keydown"
  >
    <slot />
  </section>
</template>
