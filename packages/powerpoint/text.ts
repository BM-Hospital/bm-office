import { defineExtension } from 'bm-office-core/extensions'
import { kid, kids, SLIDE_UNDERSTOOD } from 'bm-office-core/xml/parser'
import { paragraphText } from 'bm-office-core/xml/text'

export const SlideText = defineExtension({
  format: 'pptx',
  name: 'slideText',
  setup: ({ pkg, path }) => {
    const load = async () => kids(kid(await pkg.xml(path), 'sldIdLst'), 'sldId')
    let slides: ReturnType<typeof load> | undefined
    return async (index = 0) => {
      const slide = (await (slides ??= load()))[index]
      if (!Number.isInteger(index) || !slide) throw new RangeError('Invalid slide index')
      const rel = (await pkg.rels(path)).get(slide.a['r:id'])
      if (!rel || rel.external || !rel.type.endsWith('/slide') || !pkg.has(rel.target)) throw new Error('Missing slide')
      return paragraphText(pkg, rel.target, SLIDE_UNDERSTOOD)
    }
  },
})
