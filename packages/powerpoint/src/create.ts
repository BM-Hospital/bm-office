import { addDocProps, type DocProps } from 'bm-office-core/ooxml/properties'
import { OoxmlPack, Part, XML_HEAD as XML } from 'bm-office-core/ooxml/package'
import { escAttr } from 'bm-office-core/xml/raw'

import { PML_CT, pmlLayoutXml, pmlMasterXml, pmlPresentationXml, pmlSlideXml, THEME_CT } from './presentation-xml'

// ---------------------------------------------------------------- blank presentation

const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

/** placeholder shape; `xfrm` [x, y, w, h] in EMU (omitted: inherited), `body` extra txBody content */
function ph(id: number, name: string, type: string | null, idx: number | null, xfrm?: number[], body = '<a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p>'): string {
  const attrs = (type ? ` type="${type}"` : '') + (idx !== null ? ` idx="${idx}"` : '')
  const sp = xfrm ? `<p:spPr><a:xfrm><a:off x="${xfrm[0]}" y="${xfrm[1]}"/><a:ext cx="${xfrm[2]}" cy="${xfrm[3]}"/></a:xfrm></p:spPr>` : '<p:spPr/>'
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${attrs}/></p:nvPr></p:nvSpPr>${sp}<p:txBody>${body}</p:txBody></p:sp>`
}

/** the Office theme of new presentations (also used by converted Keynote files) */
export const THEME =
  `${XML}<a:theme xmlns:a="${NS_A}" name="Office Theme"><a:themeElements><a:clrScheme name="Office">` +
  '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>' +
  '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>' +
  '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office">' +
  '<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
  '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
  '<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="60000"/></a:schemeClr></a:solidFill>' +
  '<a:solidFill><a:schemeClr val="phClr"><a:shade val="80000"/></a:schemeClr></a:solidFill></a:fillStyleLst>' +
  '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
  '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
  '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
  '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/></a:schemeClr></a:solidFill>' +
  '<a:solidFill><a:schemeClr val="phClr"><a:shade val="90000"/></a:schemeClr></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>'

const lvl = (n: number, sz: number, bullet: boolean) =>
  `<a:lvl${n}pPr marL="${bullet ? 228600 + (n - 1) * 457200 : 0}" indent="${bullet ? -228600 : 0}" algn="l">` +
  (bullet ? '<a:buFont typeface="Arial"/><a:buChar char="•"/>' : '<a:buNone/>') +
  `<a:defRPr sz="${sz}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl${n}pPr>`

/** One empty title slide, 16:9, Office theme; layouts: title, title and content, blank. `fresh`: a new one (see blank.ts), its texts in the language `lang` */
export function blankPptx(fresh?: { lang: string; props: DocProps }): Promise<Blob> {
  const own = (xml: string) => (fresh ? xml.replaceAll('lang="en-US"', `lang="${escAttr(fresh.lang)}"`) : xml)
  const W = 12192000
  const H = 6858000
  const pack = new OoxmlPack('ppt/presentation.xml', `${PML_CT}.presentation`)
  const master = new Part('ppt/slideMasters/slideMaster1.xml')
  const layoutIds = [1, 2, 3].map((n) => `<p:sldLayoutId id="${2147483648 + n}" r:id="${master.rel('slideLayout', `../slideLayouts/slideLayout${n}.xml`)}"/>`).join('')
  master.rel('theme', '../theme/theme1.xml')
  pack.addPart(
    master,
    own(pmlMasterXml({
      bg: '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>',
      shapes:
        ph(2, 'Title Placeholder 1', 'title', null, [838200, 365125, 10515600, 1325563], '<a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p>') +
        ph(3, 'Text Placeholder 2', 'body', 1, [838200, 1825625, 10515600, 4351338]),
      layoutIds,
      txStyles:
        '<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:buNone/><a:defRPr sz="4400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>' +
        `<p:bodyStyle>${lvl(1, 2800, true)}${lvl(2, 2400, true)}${lvl(3, 2000, true)}${lvl(4, 1800, true)}${lvl(5, 1800, true)}</p:bodyStyle>` +
        `<p:otherStyle>${lvl(1, 1800, false)}</p:otherStyle></p:txStyles>`,
    })),
    `${PML_CT}.slideMaster+xml`,
    true,
  )
  const center = (sz: number, anchor: string) => `<a:bodyPr anchor="${anchor}"/><a:lstStyle><a:lvl1pPr algn="ctr"><a:buNone/><a:defRPr sz="${sz}"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr lang="en-US"/></a:p>`
  const layouts: [string, string, string][] = [
    ['title', 'Title Slide', ph(2, 'Title 1', 'ctrTitle', null, [1524000, 1122363, 9144000, 2387600], center(6000, 'b')) + ph(3, 'Subtitle 2', 'subTitle', 1, [1524000, 3602038, 9144000, 1655762], center(2400, 't'))],
    ['obj', 'Title and Content', ph(2, 'Title 1', 'title', null) + ph(3, 'Content Placeholder 2', null, 1)],
    ['blank', 'Blank', ''],
  ]
  layouts.forEach(([type, name, shapes], i) => {
    const lp = new Part(`ppt/slideLayouts/slideLayout${i + 1}.xml`)
    lp.rel('slideMaster', '../slideMasters/slideMaster1.xml')
    pack.addPart(lp, own(pmlLayoutXml(shapes, { type, name })), `${PML_CT}.slideLayout+xml`, true)
  })
  const slide = new Part('ppt/slides/slide1.xml')
  slide.rel('slideLayout', '../slideLayouts/slideLayout1.xml')
  pack.addPart(slide, own(pmlSlideXml(ph(2, 'Title 1', 'ctrTitle', null) + ph(3, 'Subtitle 2', 'subTitle', 1))), `${PML_CT}.slide+xml`, true)
  pack.add('ppt/theme/theme1.xml', THEME, THEME_CT)
  const pres = new Part('ppt/presentation.xml')
  const mRid = pres.rel('slideMaster', 'slideMasters/slideMaster1.xml')
  const sRid = pres.rel('slide', 'slides/slide1.xml')
  pres.rel('theme', 'theme/theme1.xml')
  pack.addMain(pres, pmlPresentationXml({ masterIds: `<p:sldMasterId id="2147483648" r:id="${mRid}"/>`, sldIds: `<p:sldId id="256" r:id="${sRid}"/>`, cx: W, cy: H }))
  addDocProps(pack, fresh?.props)
  return pack.pack()
}
