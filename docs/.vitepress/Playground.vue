<script setup lang="ts">
import { onMounted, onBeforeUnmount, ref, watch } from 'vue'
import { useData, useRouter, withBase } from 'vitepress'
import type { MountedViewer } from 'bm-office/editor'
const samples = [
  { label: 'Word', kind: 'docx', file: 'ban-tin.docx', color: '#3265dc' },
  { label: 'Excel', kind: 'xlsx', file: 'chi-phi.xlsx', color: '#118261' },
  { label: 'PowerPoint', kind: 'pptx', file: 'ke-hoach.pptx', color: '#d45128' },
]
const { isDark, lang } = useData()
const en = lang.value === 'en-US'
const router = useRouter()
const previous = router.onBeforeRouteChange
const picker = ref<HTMLInputElement>()
const container = ref<HTMLDivElement>()
const active = ref('')
const busy = ref(true)
const dirty = ref(false)
const error = ref('')
const expanded = ref(false)
let editor: MountedViewer | undefined
let host: HTMLDivElement
let request = 0
const canLeave = () =>
  !dirty.value ||
  window.confirm(
    en ? 'Discard unsaved changes and continue?' : 'Tệp còn thay đổi chưa lưu. Bạn muốn bỏ thay đổi và tiếp tục?',
  )
async function load(source: File | string) {
  if (!canLeave()) return
  const id = ++request
  busy.value = true
  error.value = ''
  try {
    const [api, file] = await Promise.all([
      import('bm-office/editor'),
      typeof source === 'string'
        ? fetch(withBase('/demo/' + source)).then(async (res) => {
            if (!res.ok) throw new Error(en ? 'Could not load the sample.' : 'Không tải được tệp mẫu.')
            return new File([await res.blob()], source)
          })
        : source,
    ])
    if (id !== request) return
    editor?.destroy()
    dirty.value = false
    editor = api.mount(host, {
      src: file,
      name: file.name,
      editable: true,
      theme: isDark.value ? 'dark' : 'light',
      locale: lang.value,
      strings: en
        ? undefined
        : {
            file: {
              menu: 'Tệp',
              new: 'Tạo mới',
              newDocx: 'Văn bản',
              newXlsx: 'Bảng tính',
              newPptx: 'Bản trình bày',
              open: 'Mở…',
              save: 'Lưu',
              rename: 'Đổi tên…',
              downloadAs: 'Tải xuống dưới dạng',
              print: 'In',
              details: 'Thông tin tài liệu',
              importCsv: 'Nhập CSV vào trang tính mới…',
            },
            zoom: { fit: 'Vừa' },
            edit: {
              undo: 'Hoàn tác',
              redo: 'Làm lại',
              bold: 'In đậm',
              italic: 'In nghiêng',
              underline: 'Gạch chân',
              strike: 'Gạch ngang',
              textColor: 'Màu chữ',
              automatic: 'Tự động',
              font: 'Phông chữ',
            },
            toolbar: { label: 'Thanh công cụ', fontSize: 'Cỡ chữ', moreTools: 'Công cụ khác' },
            docx: {
              review: 'Xem lại',
              status: (p, n, w, locale, sel) =>
                `Trang ${p}/${n} · ${sel === undefined ? '' : sel + '/'}${w.toLocaleString(locale)} từ`,
            },
            xlsx: {
              rowsMenu: 'Hàng',
              status: (r, c) => `${r.toLocaleString('vi-VN')} hàng × ${c.toLocaleString('vi-VN')} cột`,
            },
            pptx: {
              show: 'Trình chiếu',
              present: 'Trình chiếu',
              insert: 'Chèn',
              slide: 'Trang chiếu',
              layout: 'Bố cục',
              arrange: 'Sắp xếp',
              clickToEdit: 'Chọn hình hoặc văn bản để chỉnh sửa',
              status: (i, n) => `Trang chiếu ${i}/${n}`,
            },
            kind: { docx: 'Tài liệu Word', xlsx: 'Bảng tính Excel', pptx: 'Bản trình bày PowerPoint' },
            converted: { rtf: 'Văn bản định dạng RTF' },
            common: { cancel: 'Hủy', close: 'Đóng', save: 'Lưu', delete: 'Xóa', edit: 'Sửa', apply: 'Áp dụng' },
            bar: {
              view: 'Xem',
              edit: 'Chỉnh sửa',
              save: 'Lưu',
              download: 'Tải xuống',
              comments: 'Bình luận',
              saveTitle: 'Lưu bản sao (Ctrl+S)',
              opening: 'Đang mở…',
              toEdit: 'Chỉnh sửa tài liệu',
              toView: 'Chuyển sang chế độ xem',
            },
          },
      onDirtyChange(value) {
        dirty.value = value
      },
      onLoad(client) {
        busy.value = false
        active.value = client.kind
      },
      onError() {
        busy.value = false
      },
    })
  } catch (e) {
    if (id !== request) return
    busy.value = false
    error.value = e instanceof Error ? e.message : String(e)
  }
}
function pick() {
  const input = picker.value!
  const file = input.files?.[0]
  input.value = ''
  if (file) void load(file)
}
watch(isDark, (dark) => editor?.update({ theme: dark ? 'dark' : 'light' }))
onMounted(() => {
  host = document.createElement('div')
  host.style.height = '100%'
  container.value!.append(host)
  router.onBeforeRouteChange = async (to) => canLeave() && (await previous?.(to)) !== false
  const sample = samples.find((s) => s.kind === new URLSearchParams(location.search).get('file')) ?? samples[0]
  void load(sample.file)
})
onBeforeUnmount(() => {
  request++
  router.onBeforeRouteChange = previous
  editor?.destroy()
})
</script>
<template>
  <main class="studio" :class="{ expanded }">
    <div class="tools">
      <span class="caption">{{ en ? 'Samples' : 'Tệp mẫu' }}</span>
      <button
        v-for="s in samples"
        :key="s.kind"
        class="sample"
        :style="{ '--accent': s.color }"
        :aria-pressed="s.kind === active"
        :aria-label="(en ? 'Open sample ' : 'Mở tệp mẫu ') + s.label"
        @click="load(s.file)"
      >
        <b>{{ s.label[0] }}</b><span>{{ s.label }}</span>
      </button>
      <span class="state" role="status">{{
        busy ? (en ? 'Opening…' : 'Đang mở…') : dirty ? (en ? 'Unsaved' : 'Chưa lưu') : ''
      }}</span>
      <input
        ref="picker"
        hidden
        type="file"
        accept=".docx,.rtf,.doc,.xlsx,.xls,.pptx,.ppt,.csv,.docm,.xlsm,.pptm,.odt,.ods,.odp"
        @change="pick"
      />
      <button class="open" @click="picker?.click()">
        <svg viewBox="0 0 24 24" aria-hidden="true">
          <path d="M3 18V5a1 1 0 0 1 1-1h6l2 3h8a1 1 0 0 1 1 1v2M3 19l3-8h16l-3 8z" /></svg
        >{{ en ? 'Open file' : 'Mở tệp' }}
      </button>
      <button
        class="expand"
        :aria-label="expanded ? (en ? 'Collapse' : 'Thu nhỏ') : en ? 'Expand' : 'Mở rộng'"
        @click="expanded = !expanded"
      >
        <svg viewBox="0 0 24 24" aria-hidden="true">
          <path :d="expanded ? 'M9 3v6H3m12-6v6h6M9 21v-6H3m12 6v-6h6' : 'M3 9V3h6m6 0h6v6M3 15v6h6m6 0h6v-6'" />
        </svg>
      </button>
    </div>
    <div v-if="error" role="alert">{{ error }}</div>
    <div ref="container" class="editor"></div>
  </main>
</template>
<style scoped>
.studio {
  height: calc(100dvh - var(--vp-nav-height, 64px));
  display: flex;
  flex-direction: column;
  background: var(--vp-c-bg-soft);
  padding: 0 14px 12px;
}
.studio.expanded {
  position: fixed;
  inset: 0;
  z-index: 100;
  height: 100dvh;
}
.tools,
button {
  display: flex;
  align-items: center;
  gap: 8px;
}
.tools {
  padding: 10px 0;
  flex: none;
}
.caption,
.state {
  color: var(--vp-c-text-2);
  font-size: 13px;
}
.caption {
  margin: 0 6px;
}
.state {
  margin-left: auto;
}
button {
  font-weight: 600;
  font-size: 13px;
  line-height: 1;
  height: 36px;
  padding: 0 12px;
  border: 1px solid var(--vp-c-divider);
  border-radius: 9px;
  background: var(--vp-c-bg);
  white-space: nowrap;
}
button:hover {
  border-color: var(--vp-c-brand-1);
}
button:focus-visible {
  outline: 2px solid #818cf8;
  outline-offset: 2px;
}
.sample[aria-pressed='true'] {
  border-color: var(--accent);
  background: color-mix(in srgb, var(--accent) 9%, var(--vp-c-bg));
}
.sample b {
  background: var(--accent);
  color: white;
  display: grid;
  place-items: center;
  width: 21px;
  height: 23px;
  border-radius: 4px;
}
.open {
  background: #4f46e5;
  color: white;
  border-color: transparent;
  padding: 0 16px;
}
.open:hover {
  background: #4338ca;
}
.expand {
  padding: 0 9px;
}
svg {
  fill: none;
  stroke: currentColor;
  stroke-width: 1.75;
  stroke-linejoin: round;
  stroke-linecap: round;
  width: 18px;
  height: 18px;
}
.editor {
  flex: 1;
  min-height: 0;
  border: 1px solid var(--vp-c-divider);
  border-radius: 10px;
  overflow: hidden;
  background: var(--vp-c-bg);
  box-shadow: 0 3px 10px #13154606;
}
@media (max-width: 760px) {
  .caption,
  .sample span {
    display: none;
  }
  .sample {
    padding: 0 6px;
  }
  .studio {
    padding: 0 4px 4px;
  }
  .tools {
    gap: 4px;
  }
  .state {
    font-size: 11px;
  }
  .open {
    padding: 0 9px;
  }
}
</style>
