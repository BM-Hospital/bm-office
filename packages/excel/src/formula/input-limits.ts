import { INTERSECT, parseFormula, type Ast } from './parser'

const literalError = 'A text literal in a formula cannot exceed 255 characters.'

// This check belongs to typed input only. Imported formulas must survive round trips.
// Walk explicitly so a long chain of binary operators never consumes the call stack.
export function formulaLimit(formula: string): string | undefined {
  let root: Ast
  try {
    root = parseFormula(formula)
  } catch {
    return undefined
  }
  const stack: [Ast, number][] = [[root, 0]]
  while (stack.length) {
    const [node, depth] = stack.pop()!
    switch (node.type) {
      case 'str':
        if (node.value.length > 255) return literalError
        break
      case 'array':
        if (node.rows.some((row) => row.some((v) => typeof v === 'string' && v.length > 255))) return literalError
        break
      case 'percent':
      case 'unary':
        stack.push([node.arg, depth])
        break
      case 'binary':
      case 'range':
        stack.push([node.right, depth], [node.left, depth])
        break
      case 'union':
        for (const item of node.items) stack.push([item, depth])
        break
      case 'invoke':
      case 'call': {
        if (node.args.length > 255) return 'A function cannot have more than 255 arguments.'
        const operator = node.type === 'call' && [INTERSECT, 'SINGLE', 'ANCHORARRAY'].includes(node.name)
        const next = operator ? depth : depth + 1
        if (next > 64) return 'Excel supports up to 64 nested functions.'
        if (node.type === 'invoke') stack.push([node.fn, depth])
        for (const arg of node.args) stack.push([arg, next])
      }
    }
  }
}
