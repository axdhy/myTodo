<script setup lang="ts">
import { watch, ref } from "vue";
import { EditorContent, useEditor } from "@tiptap/vue-3";
import StarterKit from "@tiptap/starter-kit";
import Link from "@tiptap/extension-link";
import Underline from "@tiptap/extension-underline";
import {
  Bold,
  Italic,
  Underline as UnderlineIcon,
  List,
  ListOrdered,
  Link as LinkIcon,
  Unlink,
} from "lucide-vue-next";
const props = defineProps<{ modelValue: string }>();
const emit = defineEmits<{ "update:modelValue": [value: string] }>();
const linkMode = ref(false),
  href = ref(""),
  error = ref("");
const content = (raw: string) => {
  const value = raw.replace(/&lt;br\s*\/?&gt;/gi, "<br>");
  return /^<(p|ul|ol|h[1-6]|blockquote|pre)[\s>]/i.test(value)
    ? value
    : `<p>${value
        .replace(/<br\s*\/?>/gi, "\n")
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll("\n", "<br>")}</p>`;
};
const editor = useEditor({
  extensions: [
    StarterKit.configure({ link: false, underline: false }),
    Underline,
    Link.configure({
      openOnClick: false,
      HTMLAttributes: { rel: "noopener noreferrer nofollow", target: "_blank" },
      isAllowedUri: (url, ctx) =>
        /^(https?:|mailto:)/i.test(url) && ctx.defaultValidate(url),
    }),
  ],
  content: content(props.modelValue),
  editorProps: {
    attributes: {
      "aria-label": "任务备注",
      role: "textbox",
      "aria-multiline": "true",
    },
  },
  onUpdate: ({ editor }) =>
    emit("update:modelValue", editor.isEmpty ? "" : editor.getHTML()),
});
watch(
  () => props.modelValue,
  (value) => {
    if (
      editor.value &&
      value !== editor.value.getHTML() &&
      !(editor.value.isEmpty && !value)
    )
      editor.value.commands.setContent(content(value), { emitUpdate: false });
  },
);
function setLink() {
  if (!/^(https?:\/\/|mailto:)/i.test(href.value)) {
    error.value = "请输入 http、https 或 mailto 链接";
    return;
  }
  editor.value
    ?.chain()
    .focus()
    .extendMarkRange("link")
    .setLink({ href: href.value })
    .run();
  linkMode.value = false;
  error.value = "";
}
</script>
<template>
  <section class="detail-card note-editor">
    <div v-if="editor" class="note-toolbar">
      <button
        type="button"
        aria-label="加粗"
        :class="{ active: editor.isActive('bold') }"
        @click="editor.chain().focus().toggleBold().run()"
      >
        <Bold :size="14" /></button
      ><button
        type="button"
        aria-label="斜体"
        :class="{ active: editor.isActive('italic') }"
        @click="editor.chain().focus().toggleItalic().run()"
      >
        <Italic :size="14" /></button
      ><button
        type="button"
        aria-label="下划线"
        :class="{ active: editor.isActive('underline') }"
        @click="editor.chain().focus().toggleUnderline().run()"
      >
        <UnderlineIcon :size="14" /></button
      ><span /><button
        type="button"
        aria-label="项目符号列表"
        :class="{ active: editor.isActive('bulletList') }"
        @click="editor.chain().focus().toggleBulletList().run()"
      >
        <List :size="15" /></button
      ><button
        type="button"
        aria-label="编号列表"
        :class="{ active: editor.isActive('orderedList') }"
        @click="editor.chain().focus().toggleOrderedList().run()"
      >
        <ListOrdered :size="15" /></button
      ><button
        type="button"
        aria-label="添加链接"
        @click="
          href = editor.getAttributes('link').href || '';
          linkMode = !linkMode;
        "
      >
        <LinkIcon :size="14" /></button
      ><button
        v-if="editor.isActive('link')"
        type="button"
        aria-label="移除链接"
        @click="editor.chain().focus().unsetLink().run()"
      >
        <Unlink :size="14" />
      </button>
    </div>
    <form v-if="linkMode" class="note-link-form" @submit.prevent="setLink">
      <input
        v-model="href"
        aria-label="链接地址"
        placeholder="https://…"
      /><button>确定</button>
    </form>
    <small v-if="error" class="error-inline">{{ error }}</small
    ><EditorContent :editor="editor" /><span
      v-if="editor?.isEmpty"
      class="note-placeholder"
      >添加备注</span
    >
  </section>
</template>
