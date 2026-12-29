import { describe, expect, it, vi } from 'vitest'
import { BufferSource } from '../packages/core/src/archive/source'
import { LimitError } from '../packages/core/src/utils/limits'
import { MAX_XML_DEPTH, MAX_XML_TAG, SaxParser, TreeBuilder, parseXml } from '../packages/core/src/xml/parser'
import { ZipArchive } from '../packages/core/src/archive/zip'
import { writeZip, ZIP64 } from '../packages/core/src/archive/zipwrite'

async function archive() {
  const blob = await writeZip(new Map([['part.xml', '<p>' + 'a'.repeat(8192) + '</p>']]))
  const bytes = new Uint8Array(await blob.arrayBuffer())
  const view = new DataView(bytes.buffer)
  const directory = view.getUint32(bytes.length - 22 + 16, true)
  return { bytes, view, directory }
}

describe('shared Office ZIP reader', () => {
  it('opens a small archive in one source read, including a non-zero buffer offset', async () => {
    const { bytes } = await archive()
    const padded = new Uint8Array(bytes.length + 5)
    padded.set(bytes, 5)
    const source = new BufferSource(padded.subarray(5))
    const read = vi.spyOn(source, 'read')
    const zip = await ZipArchive.open(source)
    expect(read).toHaveBeenCalledTimes(1)
    expect(await zip.text('part.xml')).toBe('<p>' + 'a'.repeat(8192) + '</p>')
  })

  it('requests the full directory when the tail contains only part of it', async () => {
    const name = 'a'.repeat(65530)
    const blob = await writeZip(new Map([[name, '<p/>']]))
    const source = new BufferSource(await blob.arrayBuffer())
    const read = vi.spyOn(source, 'read')
    const zip = await ZipArchive.open(source)
    expect(read).toHaveBeenCalledTimes(2)
    expect(await zip.text(name)).toBe('<p/>')
  })

  it('fails cleanly when the directory entry runs past its end', async () => {
    const { bytes, view, directory } = await archive()
    view.setUint16(directory + 32, 1, true)
    await expect(ZipArchive.open(new BufferSource(bytes))).rejects.toThrow(/directory is incomplete/)
  })

  it('requires ZIP64 metadata when an entry uses the size sentinel', async () => {
    const { bytes, view, directory } = await archive()
    view.setUint32(directory + 24, 0xffffffff, true)
    await expect(ZipArchive.open(new BufferSource(bytes))).rejects.toThrow(/ZIP64 entry is incomplete/)
  })

  it('still reads ZIP64 sizes and offsets from a complete extra field', async () => {
    const threshold = ZIP64.at
    try {
      ZIP64.at = 16
      const text = '<p>' + 'abc'.repeat(1000) + '</p>'
      const blob = await writeZip(
        new Map([
          ['first.xml', text],
          ['last.xml', text],
        ]),
      )
      const zip = await ZipArchive.open(new BufferSource(await blob.arrayBuffer()))
      expect(await zip.text('last.xml')).toBe(text)
    } finally {
      ZIP64.at = threshold
    }
  })

  it('counts actual unpacked bytes even if the directory understates the size', async () => {
    const { bytes, view, directory } = await archive()
    view.setUint32(directory + 24, 1, true)
    const zip = await ZipArchive.open(new BufferSource(bytes))
    const stream = await zip.stream('part.xml', undefined, 32)
    await expect(stream.getReader().read()).rejects.toBeInstanceOf(LimitError)
  })

  it('checks CRC on complete reads', async () => {
    const { bytes, view, directory } = await archive()
    view.setUint32(directory + 16, 123, true)
    const zip = await ZipArchive.open(new BufferSource(bytes))
    await expect(zip.bytes('part.xml')).rejects.toThrow(/damaged/)
  })
})

describe('shared Office XML reader', () => {
  it('reports local names on close and skips complete subtrees', () => {
    const closed: string[] = []
    const parser = new SaxParser({
      open: (name) => name === 'skip',
      close: (name) => closed.push(name),
      text: () => {},
    })
    parser.write('<a:root><w:skip><w:p/></w:skip><v:item/><v:entry></v:entry  ></a:root>')
    parser.end()
    expect(closed).toEqual(['item', 'entry', 'root'])
  })

  it('keeps qualified names, quoted delimiters and raw text across every split', () => {
    const xml = '<w:p><w:r/><w:t a="x > y" r:id="rId1">A&amp;B</w:t></w:p>'
    for (let i = 0; i <= xml.length; i++) {
      const tree = new TreeBuilder()
      let raw = ''
      const parser = new SaxParser(tree, (segment) => {
        raw += segment
      })
      parser.write(xml.slice(0, i))
      parser.write(xml.slice(i))
      parser.end()
      expect(raw).toBe(xml)
      expect(tree.root?.c.map((c) => c.n)).toEqual(['r', 't'])
      expect(tree.root?.c[1]).toMatchObject({ a: { a: 'x > y', 'r:id': 'rId1' }, t: 'A&B' })
    }
  })

  it('cannot bypass the nesting bound with unmatched closing elements', () => {
    expect(() => parseXml('</x><x>'.concat('<x>'.repeat(MAX_XML_DEPTH)))).toThrow(/nested deeper/)
  })

  it('applies the tag limit in one chunk and in the chunk that finishes a tag', () => {
    const xml = '<x a="' + 'a'.repeat(MAX_XML_TAG) + '"/>'
    expect(() => parseXml(xml)).toThrow(/tag longer/)
    const parser = new SaxParser(new TreeBuilder())
    parser.write(xml.slice(0, 12))
    expect(() => parser.write(xml.slice(12))).toThrow(/tag longer/)
  })
})
