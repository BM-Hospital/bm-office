import { escAttr } from 'bm-office-core/xml/raw'
import { XML_HEAD } from 'bm-office-core/ooxml/package'

export const PML_CT = 'application/vnd.openxmlformats-officedocument.presentationml'
export const THEME_CT = 'application/vnd.openxmlformats-officedocument.theme+xml'
export const PML_NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'

export const PML_GRP =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
export const PML_CLRMAP =
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'

// ---------------------------------------------------------------- PresentationML helpers

/** `ppt/slides/slideN.xml` */
export function pmlSlideXml(shapes: string, opts: { bg?: string; name?: string; hidden?: boolean; attrs?: string } = {}): string {
  const show = opts.hidden ? ' show="0"' : ''
  const name = opts.name !== undefined ? ` name="${escAttr(opts.name)}"` : ''
  return `${XML_HEAD}<p:sld ${PML_NS}${show}${opts.attrs ?? ''}><p:cSld${name}>${opts.bg ?? ''}<p:spTree>${PML_GRP}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
}

/** `ppt/slideLayouts/slideLayoutN.xml` */
export function pmlLayoutXml(shapes: string, opts: { name: string; type?: string; bg?: string; attrs?: string }): string {
  const type = opts.type ? ` type="${opts.type}"` : ''
  return `${XML_HEAD}<p:sldLayout ${PML_NS}${type} preserve="1"${opts.attrs ?? ''}><p:cSld name="${escAttr(opts.name)}">${opts.bg ?? ''}<p:spTree>${PML_GRP}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`
}

/** `ppt/slideMasters/slideMasterN.xml` */
export function pmlMasterXml(opts: { bg: string; shapes?: string; layoutIds: string; txStyles: string }): string {
  return `${XML_HEAD}<p:sldMaster ${PML_NS}><p:cSld>${opts.bg}<p:spTree>${PML_GRP}${opts.shapes ?? ''}</p:spTree></p:cSld>${PML_CLRMAP}<p:sldLayoutIdLst>${opts.layoutIds}</p:sldLayoutIdLst>${opts.txStyles}</p:sldMaster>`
}

/** `ppt/presentation.xml` */
export function pmlPresentationXml(opts: { masterIds: string; sldIds: string; cx: number; cy: number; notesIds?: string; notesCx?: number; notesCy?: number; attrs?: string }): string {
  return (
    `${XML_HEAD}<p:presentation ${PML_NS} saveSubsetFonts="1"${opts.attrs ?? ''}><p:sldMasterIdLst>${opts.masterIds}</p:sldMasterIdLst>${opts.notesIds ?? ''}` +
    `${opts.sldIds ? `<p:sldIdLst>${opts.sldIds}</p:sldIdLst>` : ''}<p:sldSz cx="${opts.cx}" cy="${opts.cy}"/><p:notesSz cx="${opts.notesCx ?? 6858000}" cy="${opts.notesCy ?? 9144000}"/></p:presentation>`
  )
}
