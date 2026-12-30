<script setup lang="ts">
import { withBase, useData } from 'vitepress'
import { version } from '../../../package.json'
const { lang } = useData()
const en = lang.value === 'en-US'
const link = (path: string) => withBase((en ? '/en/' : '/') + path + '.html')
const t = (vi: string, english: string) => (en ? english : vi)

const rows = [
  [t('Cây giống', 'Seedlings'), '24', '15.000', '360.000'],
  [t('Đất trồng', 'Soil'), '8', '45.000', '360.000'],
  [t('Bình tưới', 'Watering cans'), '3', '85.000', '255.000'],
  [t('Găng tay', 'Gloves'), '12', '12.500', '150.000'],
  [t('Bảng tên', 'Plant labels'), '6', '18.000', '108.000'],
]
const modules = [
  {
    title: 'Word',
    type: 'DOCX · RTF',
    color: '#3265dc',
    path: 'M5 6h14M5 10h14M5 14h14M5 18h9',
    body: t(
      'Soạn văn bản, đọc bình luận và chuyển tệp RTF sang DOCX.',
      'Edit text, read comments and convert between RTF and DOCX.',
    ),
  },
  {
    title: 'Excel',
    type: 'XLSX',
    color: '#118261',
    path: 'M4 5h16v14H4zM4 10h16M4 14.5h16M10 5v14',
    body: t(
      'Cập nhật dữ liệu, kiểm tra giá trị nhập và tính lại công thức.',
      'Update cells, validate input and recalculate formulas.',
    ),
  },
  {
    title: 'PowerPoint',
    type: 'PPTX',
    color: '#cf5728',
    path: 'M4 5h16v12H4zM12 17v3M8 20h8M8 13v-2M12 13V8M16 13v-3',
    body: t(
      'Đọc nội dung, chỉnh sửa văn bản và xem từng trang chiếu.',
      'Read slide content, edit text and preview presentations.',
    ),
  },
]
</script>

<template>
  <main class="office">
    <section class="intro">
      <div class="copy">
        <div class="label">
          <a href="https://www.npmjs.com/package/bm-office">bm-office · v{{ version }}</a> TypeScript · MIT
        </div>
        <h1>
          {{ t('Soạn thảo Office', 'Office editing') }}<br /><em>{{ t('ngay trên web.', 'in the browser.') }}</em>
        </h1>
        <p class="lead">
          {{
            t(
              'Nhúng trình soạn thảo Word, Excel và PowerPoint vào ứng dụng của bạn. Hoặc chỉ tải API để đọc dữ liệu và chuyển đổi RTF.',
              'Embed Word, Excel and PowerPoint in your app, or import just the APIs you need to read data and convert RTF files.',
            )
          }}
        </p>
        <div class="actions">
          <a class="primary" :href="link('playground')"
            >{{ t('Mở Playground', 'Try Playground') }} <span aria-hidden="true">→</span></a
          >
          <a :href="link('guide')">{{ t('Đọc hướng dẫn', 'Read the guide') }}</a>
        </div>
        <a class="ai" :href="link('skill')"
          ><code>SKILL.md</code> {{ t('Sao chép hướng dẫn cho AI', 'Copy setup instructions for AI') }} →</a
        >
      </div>
      <div class="art" aria-hidden="true">
        <div class="sheet">
          <div class="top">
            <span class="lights"><i></i><i></i><i></i></span>
            <span class="book">X</span>{{ t('Chi phí làm vườn.xlsx', 'Garden budget.xlsx') }}
          </div>
          <div class="formula"><span>D7</span><i>ƒx</i>=SUM(D2:D6)</div>
          <table>
            <thead>
              <tr>
                <th></th>
                <th>A</th>
                <th>B</th>
                <th>C</th>
                <th>D</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <th>1</th>
                <td>{{ t('Hạng mục', 'Item') }}</td>
                <td>{{ t('SL', 'Qty') }}</td>
                <td>{{ t('Đơn giá', 'Price') }}</td>
                <td>{{ t('Thành tiền', 'Amount') }}</td>
              </tr>
              <tr v-for="(row, i) in rows" :key="i">
                <th>{{ i + 2 }}</th>
                <td v-for="(value, j) in row" :key="j">{{ en ? value.replaceAll('.', ',') : value }}</td>
              </tr>
              <tr>
                <th>7</th>
                <td>{{ t('Tổng cộng', 'Total') }}</td>
                <td></td>
                <td></td>
                <td class="selected">{{ en ? '1,233,000' : '1.233.000' }}</td>
              </tr>
              <tr>
                <th>8</th>
                <td></td>
                <td></td>
                <td></td>
                <td></td>
              </tr>
            </tbody>
          </table>
          <div class="tabs">＋ <span>{{ t('Chi phí', 'Budget') }}</span> {{ t('Kế hoạch', 'Plan') }}</div>
        </div>
      </div>
    </section>
    <section class="modules" :aria-label="t('Định dạng hỗ trợ', 'Supported formats')">
      <article v-for="item in modules" :key="item.title" :style="{ '--tone': item.color }">
        <div class="heading">
          <svg
            viewBox="0 0 24 24"
            fill="none"
            stroke="currentColor"
            stroke-width="1.7"
            stroke-linejoin="round"
            stroke-linecap="round"
            aria-hidden="true"
          >
            <path :d="item.path" />
          </svg>
          <h2>{{ item.title }}</h2>
          <small>{{ item.type }}</small>
        </div>
        <p>{{ item.body }}</p>
        <a class="api" :href="link('guide') + '#' + item.title.toLowerCase()">{{ t('Xem ví dụ', 'View example') }} →</a>
      </article>
    </section>
  </main>
</template>

<style scoped>
.office {
  --ink: #141b35;
  --muted: #525d77;
  --brand: #4f46e5;
  --sheet: #fff;
  --wash: #f6f7fc;
  --rule: #e2e6ef;
  --green: #127956;
  --fill: #e9f7f1;
  max-width: 1248px;
  margin: auto;
  padding: 0 48px 64px;
  color: var(--ink);
}
:global(.dark .office) {
  --ink: #f2f4ff;
  --muted: #b3bad0;
  --brand: #aaa5ff;
  --sheet: #222636;
  --wash: #282d3e;
  --rule: #383d52;
  --green: #74deb2;
  --fill: #1c3d38;
}
.intro {
  display: grid;
  grid-template-columns: 1fr 1.07fr;
  align-items: center;
  gap: 5%;
  padding: clamp(50px, 6vw, 84px) 0;
}
.label,
.actions,
.actions a,
.heading,
.top,
.lights,
.formula,
.tabs {
  display: flex;
  align-items: center;
}
.label {
  color: var(--brand);
  font-size: 14px;
  font-weight: 650;
  gap: 10px;
}
.label a,
.ai code {
  padding: 4px 10px;
  background: var(--vp-c-brand-soft);
  border-radius: 7px;
  color: var(--brand);
  font-family: var(--vp-font-family-mono);
  font-size: 13px;
}
.ai,
.api {
  display: inline-block;
  color: var(--brand);
  font-size: 14px;
  font-weight: 600;
  margin-top: 20px;
}
.ai code {
  margin-right: 6px;
}
.ai:hover,
.api:hover,
.label a:hover {
  text-decoration: underline;
}
.label span {
  width: 22px;
  height: 2px;
  background: currentColor;
}
h1 {
  font-size: clamp(42px, 4.8vw, 64px);
  font-weight: 740;
  line-height: 1.14;
  letter-spacing: -0.05em;
  margin: 20px 0;
}
em {
  color: var(--brand);
  font-style: normal;
}
.lead {
  color: var(--muted);
  font-size: 18px;
  line-height: 1.68;
  max-width: 450px;
}
.actions {
  gap: 12px;
  flex-wrap: wrap;
  margin-top: 32px;
}
.actions a {
  justify-content: center;
  min-height: 48px;
  padding: 0 21px;
  border-radius: 10px;
  border: 1px solid var(--rule);
  font-weight: 600;
  font-size: 15px;
  gap: 12px;
}
.actions a:hover {
  border-color: var(--brand);
}
.actions .primary {
  color: white;
  background: #4f46e5;
  border-color: #4f46e5;
  box-shadow: 0 5px 12px #4f46e52a;
}
.actions .primary:hover {
  background: #4338ca;
}
.actions span {
  font-size: 21px;
}
.art {
  position: relative;
  isolation: isolate;
  padding: 7% 4%;
  border-radius: 26px;
  background:
    radial-gradient(circle at 70% 10%, #a5b4fc55, transparent 60%), linear-gradient(125deg, #818cf822, #6366f137);
  container-type: inline-size;
}
.art::before {
  content: '';
  position: absolute;
  inset: 0;
  background-image: radial-gradient(#6366f142 1px, transparent 1px);
  background-size: 16px 16px;
  z-index: -1;
}
.sheet {
  border: 1px solid var(--rule);
  border-radius: 2.6cqw;
  overflow: hidden;
  background: var(--sheet);
  box-shadow:
    0 14px 30px #20265b24,
    0 2px 4px #20265b18;
  font-size: 2.65cqw;
  font-variant-numeric: tabular-nums;
  line-height: 1.25;
}
.top {
  height: 10cqw;
  justify-content: center;
  font-weight: 600;
  gap: 1.6cqw;
}
.lights {
  position: absolute;
  left: 7%;
  gap: 1.15cqw;
}
.lights i {
  background: #fb7464;
  width: 1.9cqw;
  height: 1.9cqw;
  border-radius: 50%;
}
.lights i:nth-child(2) {
  background: #f6b94b;
}
.lights i:last-child {
  background: #44bf85;
}
.book {
  color: white;
  background: #14805b;
  padding: 0.55cqw 1.2cqw;
  border-radius: 0.7cqw;
}
.formula {
  border-block: 1px solid var(--rule);
  height: 7.5cqw;
  font-family: var(--vp-font-family-mono);
  gap: 3cqw;
}
.formula span {
  padding: 0 5cqw;
  border-right: 1px solid var(--rule);
}
.formula i {
  color: var(--muted);
}
table {
  width: 100%;
  border-collapse: collapse;
}
td,
th {
  text-align: right;
  padding: 0 2.4cqw;
  height: 6.2cqw;
  border: 1px solid var(--rule);
}
th {
  color: var(--muted);
  background: var(--wash);
  font-size: 2.35cqw;
  text-align: center;
  font-weight: 500;
}
thead th {
  border-top: 0;
  height: 5.2cqw;
}
th:first-child {
  width: 7%;
  border-left: 0;
}
td:first-of-type {
  text-align: left;
}
tbody tr:first-child td,
tbody tr:nth-last-child(2) td {
  font-weight: 650;
}
tbody tr:first-child td,
thead th:last-child {
  background: var(--fill);
  color: var(--green);
}
.selected {
  position: relative;
  outline: 2px solid var(--brand);
  outline-offset: -2px;
  color: var(--brand);
}
.selected::after {
  content: '';
  position: absolute;
  right: 0;
  bottom: 0;
  width: 1.4cqw;
  height: 1.4cqw;
  background: currentColor;
}
.tabs {
  gap: 4cqw;
  padding-left: 3cqw;
  background: var(--wash);
  color: var(--muted);
  font-size: 2.5cqw;
}
.tabs span {
  color: var(--green);
  background: var(--sheet);
  padding: 2cqw 3cqw;
  border-bottom: 2px solid;
  font-weight: 600;
}
.modules {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 18px;
}
article {
  padding: 24px;
  border-radius: 18px;
  border: 1px solid var(--rule);
  background: linear-gradient(140deg, color-mix(in srgb, var(--tone) 5%, transparent), transparent 60%);
  display: flex;
  flex-direction: column;
}
article p {
  flex: 1;
}
.api {
  color: var(--tone);
}
:global(.dark .api) {
  color: var(--brand);
}
.heading {
  gap: 12px;
}
svg {
  width: 38px;
  padding: 7px;
  background: var(--tone);
  color: white;
  border-radius: 10px;
}
h2 {
  font-size: 20px;
  letter-spacing: -0.025em;
  font-weight: 650;
}
small {
  font-size: 11px;
  font-weight: 600;
  color: var(--muted);
  letter-spacing: 0.04em;
}
article p {
  color: var(--muted);
  margin-top: 15px;
  line-height: 1.65;
}
@media (max-width: 900px) {
  .office {
    padding-inline: 24px;
  }
  .intro {
    grid-template-columns: 1fr;
    gap: 40px;
    text-align: center;
    padding: 48px 0;
  }
  .label,
  .actions {
    justify-content: center;
  }
  .label span {
    display: none;
  }
  .lead,
  .art {
    margin-inline: auto;
  }
  .art {
    width: min(100%, 550px);
    padding: 32px 18px;
  }
  .modules {
    grid-template-columns: 1fr;
    gap: 30px;
    max-width: 550px;
    margin: auto;
  }
  article p {
    margin-top: 8px;
  }
}
@media (max-width: 480px) {
  .office {
    padding-inline: 16px;
  }
  h1 {
    font-size: 10vw;
  }
  .lead {
    font-size: 16px;
  }
  .actions {
    gap: 8px;
  }
  .actions a {
    flex: 1;
    padding: 0 7px;
    font-size: 14px;
    gap: 6px;
  }
  .art {
    padding: 20px 10px;
    border-radius: 16px;
  }
}
</style>
