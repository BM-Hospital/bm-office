import { createOffice } from 'bm-office'
import { WordText } from 'bm-office/word/text'
import { expect, it, vi } from 'vitest'
import * as word from 'bm-office/word'
import * as review from 'bm-office/word/comments'
import { OpcPackage } from '../packages/core/src/archive/opc'

const commentsPath = 'word/comments.xml'
const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const body = `<w:document xmlns:w="${ns}"><w:body><w:p><w:commentRangeStart w:id="7"/><w:r><w:t>Đoạn văn</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r></w:p></w:body></w:document>`
const xml = `<w:comments xmlns:w="${ns}"><w:comment w:id="7" w:author="An" w:date="2026-12-01T00:00:00Z"><w:p><w:r><w:t>Đọc lại</w:t></w:r></w:p></w:comment></w:comments>`

async function fixture() {
  const doc = await word.create()
  doc.pkg.setPart(doc.mainPath, body)
  doc.pkg.setPart(commentsPath, xml)
  await doc.pkg.addRel(
    doc.mainPath,
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
    commentsPath,
  )
  await doc.pkg.setContentType(
    commentsPath,
    'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
  )
  return doc.pkg.save('application/vnd.openxmlformats-officedocument.wordprocessingml.document')
}

it('skips comment XML by default and preserves existing parts and anchors on an unedited save', async () => {
  const input = await fixture()
  const spy = vi.spyOn(OpcPackage.prototype, 'text')
  try {
    const doc = await word.open(input)
    expect(doc.comments).toBeUndefined()
    await word.readDocx(doc)
    expect(spy.mock.calls.some(([path]) => path === commentsPath)).toBe(false)
    const copy = await word.open(await word.saveDocx(doc))
    expect(await copy.pkg.text(commentsPath)).toBe(xml)
    expect(await copy.pkg.text(copy.mainPath)).toBe(body)
    const reopened = await review.open(await word.saveDocx(doc))
    await review.readDocx(reopened)
    const [comment] = reopened.comments.list()
    expect(comment.text).toBe('Đọc lại')
    expect(reopened.comments.inBody.has(comment.id)).toBe(true)
  } finally {
    spy.mockRestore()
  }
})

it('edits, saves and reopens comments via the optional entry', async () => {
  const doc = await review.open(await fixture())
  await review.readDocx(doc)
  const [comment] = doc.comments.list()
  doc.comments.put(comment.id, { ...comment, text: 'Đã duyệt' })
  expect(doc.dirty).toBe(true)
  const reopened = await review.open(await word.saveDocx(doc))
  await review.readDocx(reopened)
  expect(reopened.comments.list().map((c) => c.text)).toEqual(['Đã duyệt'])
  expect(reopened.comments.inBody.size).toBe(1)
  expect((await review.create()).comments.list()).toEqual([])
})

it('reads comments independently of the document model', async () => {
  const doc = await createOffice({ extensions: [WordText, review.WordComments] }).open(await fixture())
  expect(await doc.text()).toBe('\u0110o\u1ea1n v\u0103n')
  expect((await doc.comments()).map((c) => c.text)).toEqual(['\u0110\u1ecdc l\u1ea1i'])
})
