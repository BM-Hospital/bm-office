/**
 * A part as the writers rely on it. They change parts as text, and take for granted how Office writes them; XML allows
 * much more, and other programs write it. A part is brought into the one form where it is read to be changed
 * (`OpcPackage.text` and `plainStream`), so no writer has variants of its own:
 *
 * - attribute values in double quotes, nothing around `=`, no `>` inside a value, no white space before `>`;
 * - no comments, processing instructions or CDATA sections; no character references for plain ASCII;
 * - UTF-8, and declared so;
 * - the prefixes Office writes for the namespaces the writers make elements of (`w:`, `a:`, `r:`…), and no prefix in
 *   relationships and content types. (The spreadsheet's main namespace keeps what it has: its writers take the prefix.)
 *
 * A part of WordprocessingML keeps its quotes, comments, processing instructions and CDATA sections: the DOCX writer
 * reads it as a tree and keeps what no edit reached as written. Only its prefixes, its character references and white
 * space in its closing tags are brought into the form. (Where prefixes are renamed, every tag is written again, with
 * double quotes; and a comment or instruction before the root element is dropped, what the part is not being known
 * there yet.)
 *
 * What is in the form already comes out as it went in, character for character.
 */
import { MAX_XML_TAG, utf8Declaration, xmlEncoding } from './parser'

const OOXML = 'http://schemas.openxmlformats.org/'
const STRICT = 'http://purl.oclc.org/ooxml/'

/** namespace → the prefix the writers know it by ('': the default namespace) */
const PREFIX = new Map<string, string>(
  (
    [
      ['w', 'wordprocessingml/2006/main', 'wordprocessingml/main'],
      ['p', 'presentationml/2006/main', 'presentationml/main'],
      ['a', 'drawingml/2006/main', 'drawingml/main'],
      ['r', 'officeDocument/2006/relationships', 'officeDocument/relationships'],
      ['wp', 'drawingml/2006/wordprocessingDrawing', 'drawingml/wordprocessingDrawing'],
      ['pic', 'drawingml/2006/picture', 'drawingml/picture'],
      ['m', 'officeDocument/2006/math', 'officeDocument/math'],
      ['mc', 'markup-compatibility/2006'],
      ['', 'package/2006/relationships'],
      ['', 'package/2006/content-types'],
    ] as const
  ).flatMap(([prefix, a, b]) => [[OOXML + a, prefix] as const, ...(b ? [[STRICT + b, prefix] as const] : [])]),
)

/** a `<` that does not begin a tag written in the form */
const ODD = /<(?!(?:[^\s<>/!?"'=]+(?:\s+[^\s<>/"'=]+="[^"<>]*")*(?:\s*\/)?>|\/[^\s<>/"'=]+>))/g
/**
 * the same for a part of WordprocessingML: a closing tag with white space, or one the chunk cuts; and what begins a
 * comment, an instruction or a CDATA section, whose content is not looked at
 */
const ODD_WORD = /<[!?]|<\/[^\s<>]*\s+>|<\/[^<>]*$|<$/g
const ATTR = /([^\s=/]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g
/** the attributes of Markup Compatibility whose values name prefixes */
const NAMES_PREFIXES = /^(?:[\w.-]+:)?(?:Ignorable|MustUnderstand|ProcessContent|PreserveElements|PreserveAttributes)$|^Requires$/

/** prefix as written in the part → what it stands for, and the prefix it is written with */
type Scope = Map<string, { uri: string; out: string }>
/**
 * In a `Scope`, under what no prefix is: the default namespace as it is written here. It stays declared where the prefix
 * it came from has since been given to another namespace.
 */
const DEFAULT = ' '

const plainRefs = (s: string) =>
  s.indexOf('&#') < 0
    ? s
    : s.replace(/&#(x[0-9a-fA-F]+|\d+);/g, (m, e: string) => {
        const c = e[0] === 'x' ? parseInt(e.slice(1), 16) : parseInt(e, 10)
        const ch = c >= 0x20 && c < 0x7f ? String.fromCharCode(c) : ''
        return ch && !'"&\'<>'.includes(ch) ? ch : m
      })

const escCdata = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

/** the namespace of `xsi:type`, whose value is a name with a prefix */
const XSI = 'http://www.w3.org/2001/XMLSchema-instance'

const PIECE = 1 << 16

class PlainXml {
  private buf = ''
  /** inside a comment, an instruction or a CDATA section that ends in a later chunk: what ends it */
  private until = ''
  /** the pieces of a tag whose end is in a later chunk */
  private held: string[] = []
  private heldLength = 0
  /** the quote the tag looked at is inside of where the characters end (0: none) */
  private quote = 0
  /** the first half of a character whose second has not come out yet */
  private high = ''
  private rootSeen = false
  /** a comment, an instruction or a CDATA section went just before the characters that come next */
  private joined = false
  /** a part of WordprocessingML */
  private word = false
  /** the open elements, when prefixes are being renamed */
  private stack?: { name: string; scope: Scope }[]

  push(chunk: string, final: boolean): string {
    // (a piece at a time: an engine runs a pattern over a string of megabytes many times slower)
    let out = this.high
    this.high = ''
    let at = 0
    do out += this.piece(chunk.slice(at, at + PIECE), final && at + PIECE >= chunk.length)
    while ((at += PIECE) < chunk.length)
    // (what is given out is encoded by itself: half a character would be written as U+FFFD)
    const last = out.charCodeAt(out.length - 1)
    if (!final && last >= 0xd800 && last < 0xdc00) {
      this.high = out.slice(-1)
      out = out.slice(0, -1)
    }
    return out
  }

  /** where the tag that is open in `s` at `from` ends; -1: not in `s` */
  private tagEnd(s: string, from: number): number {
    let q = this.quote
    for (let j = from; j < s.length; j++) {
      const c = s.charCodeAt(j)
      if (q) {
        if (c === q) q = 0
      } else if (c === 34 || c === 39) q = c
      else if (c === 62) {
        this.quote = 0
        return j
      }
    }
    this.quote = q
    return -1
  }

  private piece(chunk: string, final: boolean): string {
    if (this.held.length) {
      // (only the new characters are looked at until one of them ends the tag)
      if (!final && this.tagEnd(chunk, 0) < 0) {
        this.held.push(chunk)
        if ((this.heldLength += chunk.length) > MAX_XML_TAG) throw new Error(`XML tag longer than ${MAX_XML_TAG >> 20} MB`)
        return ''
      }
      chunk = this.held.join('') + chunk
      this.held = []
    }
    const s = this.buf + chunk
    this.buf = ''
    let out = ''
    let i = 0
    const n = s.length
    while (i < n) {
      if (this.until) {
        const e = s.indexOf(this.until, i)
        const stop = e < 0 ? (final ? n : Math.max(i, n - this.until.length + 1)) : e
        if (this.word) out += s.slice(i, stop) + (e < 0 ? '' : this.until)
        else if (this.until === ']]>') out += escCdata(s.slice(i, stop))
        if (e < 0) {
          this.buf = s.slice(stop)
          break
        }
        i = e + this.until.length
        this.until = ''
        continue
      }
      let lt: number
      if (this.rootSeen && !this.stack) {
        const odd = this.word ? ODD_WORD : ODD
        odd.lastIndex = i
        lt = odd.exec(s)?.index ?? -1
      } else lt = s.indexOf('<', i)
      let stop = lt < 0 ? n : lt
      if (lt < 0 && !final) {
        // (a character reference cut by the end of the chunk waits for the rest)
        const amp = s.lastIndexOf('&')
        if (amp >= i && amp >= n - 12 && s.indexOf(';', amp) < 0) stop = amp
      }
      let text = plainRefs(s.slice(i, stop))
      if (this.joined) {
        // (what stood between `]]` and `>` is gone, and `]]>` may not be written in text)
        text = text.replace(/^(\]{0,2})>/, '$1&gt;')
        this.joined = /^\]{0,2}$/.test(text)
      }
      out += text
      i = stop
      if (lt < 0) {
        this.buf = s.slice(i)
        break
      }
      if (n - lt < 9 && !final) {
        this.buf = s.slice(lt)
        break
      }
      const skipped = s.startsWith('<!--', lt) ? '<!--' : s.startsWith('<![CDATA[', lt) ? '<![CDATA[' : s.startsWith('<?', lt) && !/^<\?xml\s/.test(s.slice(lt, lt + 6)) ? '<?' : ''
      if (skipped) {
        this.until = skipped === '<!--' ? '-->' : skipped === '<?' ? '?>' : ']]>'
        if (this.word) out += skipped
        else this.joined = true
        i = lt + skipped.length
      } else {
        this.quote = 0
        const gt = this.tagEnd(s, lt + 1)
        if (gt < 0) {
          if (final) out += s.slice(lt)
          else {
            this.held = [s.slice(lt)]
            if ((this.heldLength = n - lt) > MAX_XML_TAG) throw new Error(`XML tag longer than ${MAX_XML_TAG >> 20} MB`)
          }
          break
        }
        this.joined = false
        out += this.tag(s.slice(lt, gt + 1))
        i = gt + 1
      }
    }
    return out
  }

  private tag(tag: string): string {
    if (tag[1] === '?') return utf8Declaration(tag)
    if (tag[1] === '!') return tag
    if (tag[1] === '/') {
      const name = tag.slice(2, -1).trim()
      return `</${this.stack?.pop()?.name ?? name}>`
    }
    const self = tag.endsWith('/>')
    const body = tag.slice(1, self ? -2 : -1)
    const name = /^[^\s/]*/.exec(body)![0]
    const attrs: [string, string][] = []
    ATTR.lastIndex = 0
    for (let m = ATTR.exec(body); m; m = ATTR.exec(body)) attrs.push([m[1], m[2] ?? m[3]])
    if (!this.rootSeen) {
      this.rootSeen = true
      // prefixes are renamed only in a part whose root binds one of these namespaces otherwise than Office does
      // (not Markup Compatibility, which Word 2007 calls `ve`: no writer counts on its prefix, and what they add with
      // `mc:` is declared when the part is written)
      const other = attrs.some(([a, v]) => {
        const want = a === 'xmlns' || a.startsWith('xmlns:') ? PREFIX.get(v) : undefined
        return want !== undefined && want !== 'mc' && want !== a.slice(6)
      })
      if (other) this.stack = []
      this.word = attrs.some(([, v]) => PREFIX.get(v) === 'w')
    }
    let outName = name
    if (this.stack) outName = this.rename(name, attrs, self)
    const as = (v: string) => plainRefs(v.replace(/"/g, '&quot;').replace(/>/g, '&gt;'))
    // (a tag in the form keeps its own white space: only what is not in it is written again)
    ODD.lastIndex = 0
    if (!this.stack && (this.word || ODD.exec(tag)?.index !== 0)) return plainRefs(tag)
    return `<${outName}${attrs.map(([a, v]) => ` ${a}="${as(v)}"`).join('')}${self ? '/' : ''}>`
  }

  /**
   * The scope inside the element `name` of scope `parent`, its namespace declarations renamed in `attrs`. A prefix is
   * never written for two namespaces where both are meant: the writers' namespaces get the writers' prefixes, and
   * another namespace that had one of them gets a prefix of its own.
   */
  private declared(parent: Scope, name: string, attrs: [string, string][]): Scope {
    // (an element in no namespace, or an `xsi:type` naming one, stays in none where a renamed one has made the default
    // namespace its own)
    if (
      (!name.includes(':') || attrs.some(([a, v]) => a.endsWith(':type') && !v.includes(':'))) && !parent.has('') && !attrs.some(([a]) => a === 'xmlns') &&
      (parent.has(DEFAULT) || attrs.some(([a, v]) => a.startsWith('xmlns:') && PREFIX.get(v) === ''))
    )
      attrs.push(['xmlns', ''])
    const at = attrs.flatMap(([a], i) => (a === 'xmlns' || a.startsWith('xmlns:') ? [i] : []))
    if (!at.length) return parent
    const scope = new Map(parent)
    for (const i of at) scope.delete(attrs[i][0].slice(6))
    /** prefix written → the namespace it stands for in this element */
    const taken = new Map([...scope.values()].map((b) => [b.out, b.uri]))
    const here = new Set<string>()
    const drop = new Set<number>()
    const bind = (prefix: string, uri: string, want: string) => {
      const free = (p: string) => (taken.get(p) ?? uri) === uri
      let out = want
      if (!free(out)) out = prefix
      for (let n = 1; !free(out); n++) out = `${prefix || 'ns'}_${n}`
      taken.set(out, uri)
      scope.set(prefix, { uri, out })
      if (!out && uri) scope.set(DEFAULT, { uri, out })
      return out
    }
    // the default namespace taken away (`xmlns=""`): what was written without a prefix gets its own again
    if (at.some((i) => attrs[i][0] === 'xmlns' && !attrs[i][1])) {
      taken.set('', '')
      scope.delete(DEFAULT)
      for (const [prefix, b] of scope) {
        if (b.out || !b.uri) continue
        const out = bind(prefix, b.uri, prefix)
        if (!here.has(out)) attrs.push([`xmlns:${out}`, b.uri])
        here.add(out)
      }
    }
    for (const known of [true, false])
      for (const i of at) {
        const [a, uri] = attrs[i]
        if (PREFIX.has(uri) !== known) continue
        const prefix = a.slice(6)
        const out = bind(prefix, uri, PREFIX.get(uri) ?? prefix)
        // declared once under its new name, also where the element declared both
        if (here.has(out)) drop.add(i)
        else {
          here.add(out)
          attrs[i] = [out ? `xmlns:${out}` : 'xmlns', uri]
        }
      }
    for (const i of [...drop].sort((a, b) => b - a)) attrs.splice(i, 1)
    return scope
  }

  /** the element's name and attributes with the prefixes the writers know (`attrs` is changed in place) */
  private rename(name: string, attrs: [string, string][], self: boolean): string {
    const parent = this.stack!.length ? this.stack![this.stack!.length - 1].scope : (new Map() as Scope)
    const scope = this.declared(parent, name, attrs)
    /** a prefix for the namespace of source prefix `p`, which is written as the default one: an attribute takes none */
    const prefixed = (p: string, uri: string) => {
      let q = p
      const free = () => ![...scope.values()].some((b) => b.out === q && b.uri !== uri) && !attrs.some(([a, v]) => a === `xmlns:${q}` && v !== uri)
      for (let n = 1; !free(); n++) q = `${p}_${n}`
      if (!attrs.some(([a]) => a === `xmlns:${q}`)) attrs.push([`xmlns:${q}`, uri])
      return q
    }
    const qualified = (q: string, attribute: boolean) => {
      const colon = q.indexOf(':')
      if (colon < 0 && attribute) return q
      const p = colon < 0 ? '' : q.slice(0, colon)
      const b = scope.get(p)
      if (!b) return q
      const out = attribute && !b.out ? prefixed(p, b.uri) : b.out
      return (out ? out + ':' : '') + q.slice(colon + 1)
    }
    for (const at of attrs) {
      const [a, v] = at
      if (a === 'xmlns' || a.startsWith('xmlns:')) continue
      if (NAMES_PREFIXES.test(a))
        at[1] = v.replace(/[^\s:]+(?=:|\s|$)(?::\S+)?/g, (w) => {
          const [p, ...rest] = w.split(':')
          return [scope.get(p)?.out || p, ...rest].join(':')
        })
      // (the value of `xsi:type` is a name too)
      else if (a.endsWith(':type') && scope.get(a.slice(0, -5))?.uri === XSI) at[1] = qualified(v, false)
      at[0] = qualified(a, true)
    }
    const out = qualified(name, false)
    if (!self) this.stack!.push({ name: out, scope })
    return out
  }
}

/** a part's text in the form the writers rely on; the text itself when it is in it */
export function plainXml(xml: string): string {
  const out = new PlainXml().push(xml, true)
  return out === xml ? xml : out
}

/** a part's bytes, decoded by their byte order mark or declaration, as UTF-8 in that form, a chunk at a time */
export function plainStream(src: ReadableStream<Uint8Array>): ReadableStream<Uint8Array> {
  const reader = src.getReader()
  const enc = new TextEncoder()
  const plain = new PlainXml()
  let dec: TextDecoder | undefined
  // the start of the part, held until there is enough of it to tell the encoding
  let head: Uint8Array = new Uint8Array(0)
  return new ReadableStream<Uint8Array>({
    async pull(ctrl) {
      for (;;) {
        const { done, value } = await reader.read()
        let bytes = value ?? new Uint8Array(0)
        if (!dec) {
          if (head.length) {
            const all = new Uint8Array(head.length + bytes.length)
            all.set(head)
            all.set(bytes, head.length)
            bytes = all
          }
          if (!done && bytes.length < 200) {
            head = bytes
            continue
          }
          dec = new TextDecoder(xmlEncoding(bytes))
        }
        const out = plain.push(done ? dec.decode(bytes) : dec.decode(bytes, { stream: true }), done)
        if (out) ctrl.enqueue(enc.encode(out))
        if (done) ctrl.close()
        if (out || done) return
      }
    },
    cancel: (reason) => reader.cancel(reason),
  })
}

/** the namespaces of the prefixes the writers write: the transitional one, and what a strict file has for it */
const WRITTEN: Record<string, [string, string?]> = {
  w: ['wordprocessingml/2006/main', 'wordprocessingml/main'],
  r: ['officeDocument/2006/relationships', 'officeDocument/relationships'],
  a: ['drawingml/2006/main', 'drawingml/main'],
  wp: ['drawingml/2006/wordprocessingDrawing', 'drawingml/wordprocessingDrawing'],
  pic: ['drawingml/2006/picture', 'drawingml/picture'],
  m: ['officeDocument/2006/math', 'officeDocument/math'],
  mc: ['markup-compatibility/2006'],
}
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'

/**
 * A part as it is written, with every prefix the writers use declared where it is used: one that no element around
 * the use declares is declared on the root. A part that declares them all is returned as it is.
 */
export function declareNamespaces(xml: string): string {
  const root = /<(?![?!])[^\s<>/]+((?:\s+[^\s=<>/]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*\/?>/.exec(xml)
  if (!root) return xml
  const onRoot = new Set([...root[1].matchAll(/\sxmlns:([^\s=]+)/g)].map((m) => m[1]))
  const known = (p: string) => p === 'w14' || Object.prototype.hasOwnProperty.call(WRITTEN, p)
  let open = false
  for (const m of xml.matchAll(/<([\w.-]+):|\s([\w.-]+):[\w.-]+="/g)) {
    const p = m[1] ?? m[2]
    if (known(p) && !onRoot.has(p)) {
      open = true
      break
    }
  }
  if (!open) return xml
  // declared further in, perhaps (as Office declares `a` and `pic` on the picture): the uses that no element declares
  const missing = new Set<string>()
  const stack: Set<string>[] = []
  let scope = onRoot
  const tags = /<!--[^]*?-->|<!\[CDATA\[[^]*?\]\]>|<\?[^]*?\?>|<(\/)?([^\s<>/!?]+)((?:\s+[^\s=<>/]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/)?>/g
  for (let m = tags.exec(xml); m; m = tags.exec(xml)) {
    const [, close, name, attrs, self] = m
    if (name === undefined) continue
    if (close) {
      scope = stack.pop() ?? onRoot
      continue
    }
    let inner = scope
    if (attrs.includes('xmlns:')) inner = new Set([...scope, ...[...attrs.matchAll(/\sxmlns:([^\s=]+)/g)].map((d) => d[1])])
    const use = (q: string) => {
      const colon = q.indexOf(':')
      const p = colon < 0 ? '' : q.slice(0, colon)
      if (known(p) && !inner.has(p)) missing.add(p)
    }
    use(name)
    if (attrs.includes(':')) for (const a of attrs.matchAll(/\s([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)) use(a[1])
    if (!self) {
      stack.push(scope)
      scope = inner
    }
  }
  if (!missing.size) return xml
  const strict = root[1].includes(STRICT)
  const add = [...missing].sort().map((p) => ` xmlns:${p}="${p === 'w14' ? W14 : (strict && WRITTEN[p][1] && STRICT + WRITTEN[p][1]) || OOXML + WRITTEN[p][0]}"`).join('')
  const end = root.index + root[0].length - (root[0].endsWith('/>') ? 2 : 1)
  return xml.slice(0, end) + add + xml.slice(end)
}
