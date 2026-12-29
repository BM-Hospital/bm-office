import { dict } from '../utils/dict'
import { escAttr } from '../xml/raw'
import { writeZip, type PartData } from '../archive/zipwrite'

export const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
export const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'

// ---------------------------------------------------------------- OPC packaging

/** the pictures a browser shows */
const WEB_MIME: Record<string, string> = dict({
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  jpe: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  ico: 'image/x-icon',
})
const BINARY = 'application/octet-stream'

const MIME: Record<string, string> = dict({
  ...WEB_MIME,
  tif: 'image/tiff',
  tiff: 'image/tiff',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
  pict: 'image/pict',
  vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
})

/** a package part and its relationships */
export class Part {
  rels: string[] = []
  private links = new Map<string, string>()
  constructor(readonly path: string) {}

  /** relationship id of a target, the same one for the same target (relationship types are the officeDocument ones: image, hyperlink…; others by their whole address) */
  rel(type: string, target: string, external = false): string {
    const key = `${type} ${target}`
    let id = this.links.get(key)
    if (!id) this.links.set(key, (id = this.addRel(type, target, external)))
    return id
  }

  /** a relationship of its own, whether or not the target has one: for references counted by their position */
  addRel(type: string, target: string, external = false): string {
    const id = `rId${this.rels.length + 1}`
    this.rels.push(`<Relationship Id="${id}" Type="${type.includes(':') ? type : `${REL_NS}/${type}`}" Target="${escAttr(target)}"${external ? ' TargetMode="External"' : ''}/>`)
    return id
  }

  get relsPath(): string {
    const slash = this.path.lastIndexOf('/')
    return `${this.path.slice(0, slash)}/_rels/${this.path.slice(slash + 1)}.rels`
  }

  relsXml(): string {
    return `${XML_HEAD}<Relationships xmlns="${PKG_REL_NS}">${this.rels.join('')}</Relationships>`
  }
}

function rootRelsXml(target: string, extra = ''): string {
  return `${XML_HEAD}<Relationships xmlns="${PKG_REL_NS}"><Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="${target}"/>${extra}</Relationships>`
}

/**
 * Collects parts, content types, relationships and media, then writes an OOXML ZIP package.
 *
 * `[Content_Types].xml` lists the parts in the order they were first declared or added, the main part before all
 * others. That order is part of what a converter writes: documents are compared by the bytes of their parts
 * (`OpcPackage.partKeys`), so a converter whose parts are listed in another order than they are written declares them.
 */
export class OoxmlPack {
  private files = new Map<string, PartData>()
  private overrides = new Map<string, string>()
  private defaults = new Set<string>()
  private rootRels: string[] = []

  /** `main`: path of the main part; `mime`: type of the package, which the main part's content type is made of */
  constructor(
    private main: string,
    private mime: string,
  ) {
    this.declare(main, `${mime}.main+xml`)
  }

  /** gives a part its place in `[Content_Types].xml` (the part itself is added later) */
  declare(path: string, contentType: string): this {
    this.overrides.set(path, contentType)
    return this
  }

  /** adds a file, with optional `<Override>` content type and part relationships */
  add(path: string, data: PartData, contentType?: string, part?: Part): this {
    this.files.set(path, data)
    if (contentType) this.declare(path, contentType)
    if (part?.rels.length) this.addRels(part)
    return this
  }

  /** adds a part that the package itself relates to (its properties) */
  addRoot(type: string, path: string, data: PartData, contentType: string): this {
    this.rootRels.push(`<Relationship Id="rId${this.rootRels.length + 2}" Type="${type}" Target="${path}"/>`)
    return this.add(path, data, contentType)
  }

  /** adds a `Part` and its `.rels` (even when `rels` is empty if `alwaysRels` is set) */
  addPart(part: Part, data: PartData, contentType: string, alwaysRels = false): this {
    this.files.set(part.path, data)
    this.declare(part.path, contentType)
    if (alwaysRels || part.rels.length) this.addRels(part)
    return this
  }

  /** writes a part's `.rels` as they are now: a part that gets relationships after it is added has this called last */
  addRels(part: Part): this {
    this.files.set(part.relsPath, part.relsXml())
    return this
  }

  /** adds the main part with its `.rels`: last, when all its relationships are known */
  addMain(part: Part, data: PartData): this {
    this.files.set(this.main, data)
    return this.addRels(part)
  }

  /** registers a `<Default>` extension (e.g. `vml`, `png`) */
  addDefault(ext: string, contentType?: string): this {
    const e = ext.toLowerCase()
    this.defaults.add(`<Default Extension="${e}" ContentType="${contentType ?? MIME[e] ?? BINARY}"/>`)
    return this
  }

  /** adds a picture under its source's file extension: one a browser shows by its type, any other (a metafile, TIFF) as binary data */
  addWebMedia(path: string, bytes: PartData): this {
    return this.addMedia(path, bytes, WEB_MIME[path.split('.').pop()!.toLowerCase()] ?? BINARY)
  }

  /** adds a binary media file and registers its extension in `[Content_Types].xml` */
  addMedia(path: string, bytes: PartData, contentType?: string): this {
    this.files.set(path, bytes)
    const ext = path.split('.').pop()?.toLowerCase()
    if (ext) this.addDefault(ext, contentType)
    return this
  }

  /** writes the ZIP blob: `[Content_Types].xml` and `_rels/.rels` first, as Office does, then the parts as added */
  pack(opts?: { undated?: boolean }): Promise<Blob> {
    return writeZip(this.parts(), this.mime, opts)
  }

  /** the files of the package, not packed */
  parts(): Map<string, PartData> {
    const overrides = [...this.overrides].map(([path, type]) => `<Override PartName="/${path}" ContentType="${type}"/>`).join('')
    const types =
      `${XML_HEAD}<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>${[...this.defaults].join('')}${overrides}</Types>`
    return new Map<string, PartData>([['[Content_Types].xml', types], ['_rels/.rels', rootRelsXml(this.main, this.rootRels.join(''))], ...this.files])
  }
}

/**
 * What an `a:blip` holds beside its picture when it has an SVG version: `r:embed` names the raster every program draws,
 * this extension the SVG the newer ones draw instead (MS-ODRAWXML). `rid`: the relationship to the SVG.
 */
export const svgBlipExt = (rid: string): string =>
  `<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="${rid}"/></a:ext></a:extLst>`

