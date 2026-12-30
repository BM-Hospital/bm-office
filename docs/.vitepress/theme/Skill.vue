<script setup lang="ts">
import { ref } from 'vue'
import { useData, withBase } from 'vitepress'
import { data as skill } from './skill.data'
const en = useData().lang.value === 'en-US'
const message = ref('')
const preview = ref<HTMLTextAreaElement>()
async function copy() {
  try {
    await navigator.clipboard.writeText(skill)
    message.value = en ? 'Copied to clipboard' : 'Đã sao chép'
  } catch {
    preview.value?.focus()
    preview.value?.select()
    message.value = en ? 'Press Ctrl+C or ⌘C to copy' : 'Nhấn Ctrl+C hoặc ⌘C để sao chép'
  }
}
</script>
<template>
  <div class="panel">
    <div class="actions">
      <button type="button" @click="copy">{{ en ? 'Copy SKILL.md' : 'Sao chép SKILL.md' }}</button>
      <a :href="withBase('/skills/bm-office/SKILL.md')" download="SKILL.md">{{ en ? 'Download' : 'Tải xuống' }} ↓</a>
      <span role="status">{{ message }}</span>
    </div>
    <textarea ref="preview" readonly aria-label="SKILL.md" spellcheck="false" :value="skill" />
  </div>
</template>
<style scoped>
.panel {
  margin: 24px 0;
  border: 1px solid var(--vp-c-divider);
  border-radius: 14px;
  overflow: hidden;
}
.actions {
  display: flex;
  align-items: center;
  gap: 14px;
  padding: 14px;
  flex-wrap: wrap;
  font-size: 14px;
}
.actions button {
  padding: 7px 14px;
  border-radius: 8px;
  color: white;
  background: var(--vp-c-brand-3);
  font-weight: 600;
}
.actions a {
  text-decoration: none;
}
.actions span {
  color: var(--vp-c-text-2);
}
textarea {
  display: block;
  width: 100%;
  resize: vertical;
  height: 410px;
  padding: 20px;
  border: 0;
  background: var(--vp-code-block-bg);
  color: var(--vp-c-text-1);
  font: 13px/1.7 var(--vp-font-family-mono);
}
textarea:focus-visible {
  outline: 2px solid var(--vp-c-brand-1);
  outline-offset: -2px;
}
</style>
