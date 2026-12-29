import { defineExtension } from 'bm-office-core/extensions'
import { DOCX_UNDERSTOOD } from 'bm-office-core/xml/parser'
import { paragraphText } from 'bm-office-core/xml/text'

export const WordText = defineExtension({
  format: 'docx',
  name: 'text',
  setup:
    ({ pkg, path }) =>
    () =>
      paragraphText(pkg, path, DOCX_UNDERSTOOD),
})
