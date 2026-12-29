/**
 * The properties of a document (title, author, dates…): what each converted format says of them, and the parts of a
 * package that hold them (`docProps/core.xml`, `app.xml`, `custom.xml`).
 */
import { type OoxmlPack, XML_HEAD } from './package'
import { escAttr, escText } from '../xml/raw'

export type CustomValue = string | number | boolean | { date: string }

export interface DocProps {
  title?: string
  subject?: string
  creator?: string
  keywords?: string
  description?: string
  category?: string
  lastModifiedBy?: string
  /** W3C date and time (`2026-01-15T10:00:00Z`) */
  created?: string
  modified?: string
  company?: string
  manager?: string
  custom?: [string, CustomValue][]
}

/** as long as a property is kept, and as many of the user's own */
const MAX_TEXT = 32767
const MAX_CUSTOM = 1000

const BAD = /[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g
const clean = (s: string | undefined) => (s ?? '').slice(0, MAX_TEXT).replace(BAD, '').trim()
const xml = (s: string) => escText(s).replace(/\r/g, '&#13;')

const CORE: [keyof DocProps, string][] = [
  ['title', 'dc:title'], ['subject', 'dc:subject'], ['creator', 'dc:creator'], ['keywords', 'cp:keywords'], ['description', 'dc:description'],
  ['category', 'cp:category'], ['lastModifiedBy', 'cp:lastModifiedBy'], ['created', 'dcterms:created'], ['modified', 'dcterms:modified'],
]

const PKG = 'application/vnd.openxmlformats-package'
const DOC = 'application/vnd.openxmlformats-officedocument'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS = 'http://schemas.openxmlformats.org/officeDocument/2006'

/** adds the parts for what `p` says (none for what it does not) to a package */
export function addDocProps(pack: OoxmlPack, p: DocProps | undefined): void {
  if (!p) return
  let core = ''
  for (const [key, tag] of CORE) {
    const v = clean(p[key] as string | undefined)
    if (v) core += `<${tag}${tag.startsWith('dcterms') ? ' xsi:type="dcterms:W3CDTF"' : ''}>${xml(v)}</${tag}>`
  }
  if (core)
    pack.addRoot(
      'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
      'docProps/core.xml',
      `${XML_HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" ` +
        `xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${core}</cp:coreProperties>`,
      `${PKG}.core-properties+xml`,
    )
  let app = ''
  for (const [tag, v] of [['Manager', p.manager], ['Company', p.company]] as const) if (clean(v)) app += `<${tag}>${xml(clean(v))}</${tag}>`
  if (app) pack.addRoot(`${REL}/extended-properties`, 'docProps/app.xml', `${XML_HEAD}<Properties xmlns="${NS}/extended-properties">${app}</Properties>`, `${DOC}.extended-properties+xml`)
  let custom = ''
  const names = new Set<string>()
  for (const [rawName, v] of p.custom ?? []) {
    const name = clean(rawName).slice(0, 255)
    // (names are unique, whatever their case)
    if (!name || names.has(name.toLowerCase()) || names.size >= MAX_CUSTOM) continue
    const value =
      typeof v === 'boolean'
        ? `<vt:bool>${v}</vt:bool>`
        : typeof v === 'number'
          ? Number.isFinite(v)
            ? Number.isInteger(v) && Math.abs(v) < 2 ** 31
              ? `<vt:i4>${v}</vt:i4>`
              : `<vt:r8>${v}</vt:r8>`
            : ''
          : typeof v === 'string'
            ? `<vt:lpwstr>${xml(clean(v))}</vt:lpwstr>`
            : v.date
              ? `<vt:filetime>${v.date}</vt:filetime>`
              : ''
    if (!value) continue
    names.add(name.toLowerCase())
    custom += `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${names.size + 1}" name="${escAttr(name)}">${value}</property>`
  }
  if (custom)
    pack.addRoot(
      `${REL}/custom-properties`,
      'docProps/custom.xml',
      `${XML_HEAD}<Properties xmlns="${NS}/custom-properties" xmlns:vt="${NS}/docPropsVTypes">${custom}</Properties>`,
      `${DOC}.custom-properties+xml`,
    )
}
