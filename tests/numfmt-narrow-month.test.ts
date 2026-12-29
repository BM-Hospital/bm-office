import { expect, test } from 'vitest'
import { formatValue } from '../packages/core/src/charts/numfmt'

test('`mmmmm` in December: the letter of the month, or all of a numbered month', () => {
  // 46000 is 9 December 2025
  expect(
    ['mmmmm', '[$-411]mmmmm', '[$-804]mmmmm', '[$-404]mmmmm', '[$-412]mmmmm'].map((f) => formatValue(46000, f).text),
  ).toEqual(['D', '12月', '12月', '12月', '12월'])
})
