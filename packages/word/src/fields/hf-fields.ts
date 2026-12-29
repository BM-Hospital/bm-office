/**
 * The fields of a header or footer part, which its dialog shows as tokens in the text and writes back from them. One
 * list for both: what reads the part to show it and what writes it anew each get theirs from here, over their own tree
 * of its XML, so that a token means the same field to both.
 */
import { fieldLabel, fieldTokens } from '../spec'

/** what the list needs of an XML tree (a child that is no element has the name '') */
export interface FieldTree<N> {
  name(n: N): string
  attr(n: N, name: string): string | undefined
  kids(n: N): readonly N[]
  text(n: N): string
}

export interface PartField<N> {
  /** what the dialog shows for it, `{DATE}`; '' for a field that is deleted: not shown, and gone with a rewrite */
  token: string
  /** its `begin` mark, or the `w:fldSimple` */
  at: N
  /** the runs (or simple fields) it is in, each with the first and the last of its children that are the field's */
  pieces: { run: N; from: number; to: number }[]
}

const RUNS: ReadonlySet<string> = new Set(['r', 'oMath', 'oMathPara', 'fldSimple'])
/** what has no paragraph or run the dialog shows */
const APART: ReadonlySet<string> = new Set(['pPr', 'rPr', 'tbl', 'Fallback'])

/** the fields that begin and end in one paragraph of `root`'s own (not of a table or a text box), outer ones only */
export function partFieldList<N>(root: readonly N[], tree: FieldTree<N>): PartField<N>[] {
  const found: { label: string; gone: boolean; at: N; pieces: PartField<N>['pieces'] }[] = []
  const paragraph = (p: N) => {
    let depth = 0
    let open: (typeof found)[number] | undefined
    let instr = ''
    let result = false
    const one = (run: N, gone: boolean) => {
      if (tree.name(run) !== 'r') {
        if (depth) open!.pieces.push({ run, from: 0, to: tree.kids(run).length - 1 })
        else if (tree.name(run) === 'fldSimple') {
          const label = fieldLabel(tree.attr(run, 'instr') ?? '')
          if (label) found.push({ label, gone, at: run, pieces: [{ run, from: 0, to: tree.kids(run).length - 1 }] })
        }
        return
      }
      const kids = tree.kids(run)
      let from = depth ? 0 : -1
      let to = kids.length - 1
      const done = () => {
        const label = fieldLabel(instr)
        if (label) found.push({ ...open!, label })
      }
      /** the field that ends in this run, where another begins after it */
      kids.forEach((c, i) => {
        const tag = tree.name(c)
        if (depth === 1 && !result && (tag === 'instrText' || tag === 'delInstrText')) instr += tree.text(c)
        if (depth && (tag === 'delInstrText' || tag === 'delText')) open!.gone = true
        if (tag !== 'fldChar') return
        const type = tree.attr(c, 'fldCharType')
        if (type === 'begin' && !depth++) {
          from = i
          to = kids.length - 1
          instr = ''
          result = false
          open = { label: '', gone, at: c, pieces: [] }
        } else if (type === 'separate' && depth === 1) result = true
        else if (type === 'end' && depth && !--depth) {
          to = i
          open!.pieces.push({ run, from, to })
          done()
          from = -1
        }
      })
      if (depth && from >= 0) open!.pieces.push({ run, from, to: kids.length - 1 })
    }
    const under = (n: N, gone: boolean) => {
      for (const c of tree.kids(n)) {
        const name = tree.name(c)
        if (!name || APART.has(name)) continue
        if (RUNS.has(name)) one(c, gone)
        else under(c, gone || name === 'del' || name === 'moveFrom')
      }
    }
    under(p, false)
  }
  const walk = (list: readonly N[]) => {
    for (const n of list) {
      const name = tree.name(n)
      if (name === 'p') paragraph(n)
      else if (name && !APART.has(name)) walk(tree.kids(n))
    }
  }
  walk(root)
  const tokens = fieldTokens(found.filter((f) => !f.gone).map((f) => f.label))
  let k = 0
  return found.map((f) => ({ token: f.gone ? '' : tokens[k++], at: f.at, pieces: f.pieces }))
}
