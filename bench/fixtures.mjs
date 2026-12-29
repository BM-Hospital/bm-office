// Build fixtures once with the original writer, independently of both timed bundles.
import { parasToDocx, sheetsToXlsx, THEME } from '@core/convert'
import { undated } from '@core/zipwrite'
import {
  OoxmlPack,
  Part,
  PML_CT,
  THEME_CT,
  pmlLayoutXml,
  pmlMasterXml,
  pmlPresentationXml,
  pmlSlideXml,
} from '@core/ooxml'

const series = (length, build) => Array.from({ length }, (_, i) => build(i + 1))
const cities = ['Hà Nội', 'Đà Nẵng', 'Cần Thơ', 'Hải Phòng']

function deck() {
  const pres = new Part('ppt/presentation.xml')
  const pack = new OoxmlPack(pres.path, PML_CT + '.presentation')
  const master = new Part('ppt/slideMasters/slideMaster1.xml')
  const layout = new Part('ppt/slideLayouts/slideLayout1.xml')
  master.rel('theme', '../theme/theme1.xml')
  layout.rel('slideMaster', '../slideMasters/slideMaster1.xml')
  const layoutId = master.rel('slideLayout', '../slideLayouts/slideLayout1.xml')
  const masterId = pres.rel('slideMaster', 'slideMasters/slideMaster1.xml')
  pack.add('ppt/theme/theme1.xml', THEME, THEME_CT)
  pack.addPart(layout, pmlLayoutXml('', { name: 'Blank', type: 'blank' }), PML_CT + '.slideLayout+xml')
  pack.addPart(
    master,
    pmlMasterXml({
      bg: '',
      layoutIds: `<p:sldLayoutId id="2147483649" r:id="${layoutId}"/>`,
      txStyles: '',
    }),
    PML_CT + '.slideMaster+xml',
  )
  const sldIds = series(40, (n) => {
    const slide = new Part(`ppt/slides/slide${n}.xml`)
    slide.rel('slideLayout', '../slideLayouts/slideLayout1.xml')
    const rid = pres.rel('slide', `slides/slide${n}.xml`)
    const shapes = series(
      8,
      (j) => `<p:sp>
      <p:nvSpPr><p:cNvPr id="${j + 1}" name="KPI ${j}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="400000" y="${j * 700000}"/><a:ext cx="10000000" cy="650000"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="vi-VN" sz="2400" b="1"/>
        <a:t>${cities[j % 4]} · Tuần ${n}</a:t></a:r><a:r><a:t> — ${n * j + 100} đơn hàng</a:t></a:r></a:p></p:txBody>
    </p:sp>`,
    ).join('')
    pack.addPart(slide, pmlSlideXml(shapes), PML_CT + '.slide+xml')
    return `<p:sldId id="${255 + n}" r:id="${rid}"/>`
  }).join('')
  pack.addMain(
    pres,
    pmlPresentationXml({
      masterIds: `<p:sldMasterId id="2147483648" r:id="${masterId}"/>`,
      sldIds,
      cx: 12192000,
      cy: 6858000,
    }),
  )
  return pack.pack({ undated: true })
}

export async function fixtures() {
  const paras = series(1000, (n) => ({
    heading: n % 20 === 1 ? 2 : undefined,
    runs: [
      { text: `Khu vực ${cities[n % 4]} · ${n}. `, set: { b: true } },
      { text: `Đã giao ${500 + n} đơn hàng, tăng ${n % 19}% so với tuần trước. ` },
      { text: 'Nguồn: Kinh doanh & vận hành.', set: { i: true } },
    ],
  }))
  const rows = series(2000, (n) =>
    [`SKU-${n}`, cities[n % 4], n, 25 + (n % 70), n * 251, n * 237, n % 10, n % 3 ? 'Đã giao' : 'Đang chuyển'].map(
      String,
    ),
  )
  return {
    docx: await undated(await (await parasToDocx(paras)).bytes()),
    xlsx: await undated(await (await sheetsToXlsx([{ name: 'Báo cáo', rows }])).bytes()),
    pptx: await (await deck()).bytes(),
  }
}
