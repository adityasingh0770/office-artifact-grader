import type { ArtifactModel, Cell, DocxModel, Finding, PptxModel, Severity, XlsxModel } from './model'
import { splitRef } from './parse'

// ---------- shared text checks ----------

const PLACEHOLDERS: [RegExp, string][] = [
  [/lorem ipsum/i, 'Lorem ipsum filler text'],
  [/\[(insert|add|your|company|name|date|tbd)[^\]]*\]/i, 'Unfilled bracket placeholder'],
  [/\{\{[^}]*\}\}/, 'Unfilled template variable'],
  [/\b(TODO|TBD|FIXME)\b/, 'TODO / TBD marker'],
  [/\bX{3,}\b/, 'XXX placeholder'],
]

/** Phrases that show a chatbot reply was pasted in without editing. */
const AI_CHATTER: [RegExp, string][] = [
  [/\bas an ai( language model)?\b/i, '"As an AI" disclaimer'],
  [/^(certainly|sure|of course|absolutely)[!,.]/i, 'Conversational opener ("Certainly!", "Sure!")'],
  [/\b(here is|here's) (the|a|an|your) (revised|updated|requested|draft|summary|document|table)/i, '"Here is the…" preamble'],
  [/\bi hope this helps\b/i, '"I hope this helps" sign-off'],
  [/\blet me know if you('d| would) like\b/i, '"Let me know if you would like…" sign-off'],
  [/\bknowledge cutoff\b/i, 'Mentions a knowledge cutoff'],
]

const BROKEN_FIELDS = /Error! (Reference source not found|Bookmark not defined|No text of specified style)/i

function textFindings(text: string, location: string): Finding[] {
  const out: Finding[] = []
  for (const [re, label] of PLACEHOLDERS)
    if (re.test(text)) out.push({ rule: 'placeholder', severity: 'error', message: `${label}: "${snippet(text, re)}"`, location })
  for (const [re, label] of AI_CHATTER)
    if (re.test(text)) out.push({ rule: 'ai-chatter', severity: 'error', message: `${label}: "${snippet(text, re)}"`, location })
  if (BROKEN_FIELDS.test(text))
    out.push({ rule: 'broken-field', severity: 'error', message: `Broken cross-reference field: "${snippet(text, BROKEN_FIELDS)}"`, location })
  return out
}

function snippet(text: string, re: RegExp): string {
  const m = re.exec(text)
  if (!m) return text.slice(0, 60)
  const start = Math.max(0, m.index - 20)
  const s = text.slice(start, m.index + m[0].length + 20).trim()
  return (start > 0 ? '…' : '') + s + (m.index + m[0].length + 20 < text.length ? '…' : '')
}

const words = (s: string) => (s.trim() ? s.trim().split(/\s+/).length : 0)

// ---------- Word ----------

export function checkDocx(doc: DocxModel): Finding[] {
  const out: Finding[] = []
  let lastHeading = 0
  let emptyRun = 0
  const seen = new Map<string, number>()
  let totalWords = 0

  doc.paragraphs.forEach((p, i) => {
    const where = `Paragraph ${i + 1}`
    const text = p.text.trim()
    totalWords += words(text)

    if (!text) {
      emptyRun++
      if (emptyRun === 3)
        out.push({ rule: 'empty-paragraphs', severity: 'info', message: 'Three or more empty paragraphs in a row: use spacing instead of blank lines.', location: where })
      return
    }
    emptyRun = 0

    if (p.headingLevel !== null && p.headingLevel > 0) {
      if (p.headingLevel > lastHeading + 1)
        out.push({
          rule: 'heading-skip',
          severity: 'warning',
          message: `Heading jumps from level ${lastHeading || 'none'} to level ${p.headingLevel} ("${text.slice(0, 50)}").`,
          location: where,
        })
      lastHeading = p.headingLevel
    }

    out.push(...textFindings(text, where))

    if (words(text) > 250)
      out.push({ rule: 'long-paragraph', severity: 'info', message: `Paragraph has ${words(text)} words; consider splitting it.`, location: where })

    if (text.length >= 40) {
      const prev = seen.get(text)
      if (prev !== undefined)
        out.push({ rule: 'duplicate-paragraph', severity: 'warning', message: `Repeats paragraph ${prev + 1} word for word.`, location: where })
      else seen.set(text, i)
    }
  })

  if (totalWords > 300 && !doc.paragraphs.some((p) => p.headingLevel !== null))
    out.push({ rule: 'no-headings', severity: 'warning', message: `${totalWords} words with no heading styles: readers and screen readers cannot navigate it.`, location: 'Document' })
  if (totalWords === 0) out.push({ rule: 'empty', severity: 'error', message: 'The document has no text.', location: 'Document' })
  return out
}

// ---------- Excel ----------

const ERROR_VALUES = new Set(['#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!', '#NULL!', '#SPILL!', '#CALC!'])

/**
 * Rewrites a formula with references relative to its own cell (R1C1 style),
 * so "=B2*C2" in row 2 and "=B3*C3" in row 3 both become "=R[0]C[-2]*R[0]C[-1]".
 * Absolute ($) parts stay absolute.
 */
export function toRelative(formula: string, cell: { row: number; col: number }): string {
  return formula.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (_m, colAbs, colLetters, rowAbs, rowDigits) => {
    const { col, row } = splitRef(`${colLetters}${rowDigits}`)
    const c = colAbs ? `C${col}` : `C[${col - cell.col}]`
    const r = rowAbs ? `R${row}` : `R[${row - cell.row}]`
    return r + c
  })
}

const cellName = (sheet: string, ref: string) => `${sheet}!${ref}`
const isAggregate = (f: string) => /^(SUM|AVERAGE|COUNTA?|MIN|MAX|MEDIAN|SUBTOTAL|PRODUCT)\(/i.test(f.trim()) && f.includes(':')

export function checkXlsx(book: XlsxModel): Finding[] {
  const out: Finding[] = []
  for (const sheet of book.sheets) {
    const filled = sheet.cells.filter((c) => c.type !== 'empty')
    if (!filled.length) {
      out.push({ rule: 'empty-sheet', severity: 'info', message: 'Sheet is empty.', location: sheet.name })
      continue
    }

    for (const c of filled) {
      const where = cellName(sheet.name, c.ref)
      if (c.type === 'error' || ERROR_VALUES.has(c.value))
        out.push({ rule: 'error-value', severity: 'error', message: `Cell shows ${c.value || 'an error'}${c.formula ? ` (formula =${c.formula})` : ''}.`, location: where })
      if (c.type === 'string' && /^\s*-?[\d,]+(\.\d+)?\s*$/.test(c.value) && c.value.replace(/\D/g, '').length > 0)
        out.push({ rule: 'number-as-text', severity: 'warning', message: `"${c.value}" is stored as text, so sums and charts skip it.`, location: where })
      if (c.type === 'string') out.push(...textFindings(c.value, where))
    }

    // files written by scripts (openpyxl, some AI tools) save formulas without results; one finding per sheet
    const uncalculated = filled.filter((c) => c.formula !== null && c.value === '')
    if (uncalculated.length) {
      const refs = uncalculated.slice(0, 5).map((c) => c.ref).join(', ') + (uncalculated.length > 5 ? ', …' : '')
      out.push({
        rule: 'not-calculated',
        severity: 'info',
        message: `${uncalculated.length} formula(s) have no saved result (${refs}): the file was never recalculated, so viewers that do not recalculate show blanks.`,
        location: sheet.name,
      })
    }

    // group by column to find inconsistent formulas and hard-coded values inside formula runs
    const byCol = new Map<number, Cell[]>()
    for (const c of filled) {
      if (!byCol.has(c.col)) byCol.set(c.col, [])
      byCol.get(c.col)!.push(c)
    }
    for (const cells of byCol.values()) {
      cells.sort((a, b) => a.row - b.row)
      // Members of a shared-formula group are consistent by construction, and a total row
      // (=SUM(D2:D6)) is meant to differ from the rows above it, so neither is compared.
      const formulaCells = cells.filter((c) => c.formula && c.sharedIndex === null && !isAggregate(c.formula))
      if (formulaCells.length >= 3) {
        const patterns = new Map<string, Cell[]>()
        for (const c of formulaCells) {
          const key = toRelative(c.formula!, c)
          if (!patterns.has(key)) patterns.set(key, [])
          patterns.get(key)!.push(c)
        }
        const majority = [...patterns.values()].sort((a, b) => b.length - a.length)[0]
        // only meaningful when most of the column clearly follows one pattern
        if (patterns.size > 1 && majority.length / formulaCells.length >= 0.6)
          for (const group of patterns.values())
            if (group !== majority)
              for (const c of group)
                out.push({ rule: 'inconsistent-formula', severity: 'warning', message: `=${c.formula} breaks the pattern of the other formulas in this column (=${majority[0].formula}).`, location: cellName(sheet.name, c.ref) })
      }
      // a plain number sitting between formulas in the same column is usually a pasted-over value
      for (let i = 1; i < cells.length - 1; i++) {
        const [above, c, below] = [cells[i - 1], cells[i], cells[i + 1]]
        if (c.formula === null && c.type === 'number' && above.formula !== null && below.formula !== null && above.row === c.row - 1 && below.row === c.row + 1)
          out.push({ rule: 'hardcoded-value', severity: 'warning', message: `Hard-coded ${c.value} between formulas: likely a formula overwritten by a typed value.`, location: cellName(sheet.name, c.ref) })
      }
    }
  }
  return out
}

// ---------- PowerPoint ----------

const MAX_WORDS = 90
const MAX_BULLETS = 7
const MIN_FONT_PT = 12

export function checkPptx(deck: PptxModel): Finding[] {
  const out: Finding[] = []
  const titles = new Map<string, number>()
  for (const s of deck.slides) {
    const where = `Slide ${s.index}`
    const bodyWords = s.paragraphs.reduce((n, p) => n + words(p), 0)
    if (!s.title && !s.paragraphs.length && !s.pictureCount)
      out.push({ rule: 'empty-slide', severity: 'warning', message: 'Slide is empty.', location: where })
    else if (!s.title)
      out.push({ rule: 'missing-title', severity: 'warning', message: 'Slide has no title, so it is unlabelled in the outline and for screen readers.', location: where })
    if (bodyWords > MAX_WORDS)
      out.push({ rule: 'text-heavy', severity: 'warning', message: `${bodyWords} words of body text (aim for under ${MAX_WORDS}).`, location: where })
    if (s.paragraphs.length > MAX_BULLETS)
      out.push({ rule: 'too-many-bullets', severity: 'warning', message: `${s.paragraphs.length} text lines (aim for ${MAX_BULLETS} or fewer).`, location: where })
    const small = s.fontSizes.filter((pt) => pt < MIN_FONT_PT)
    if (small.length)
      out.push({ rule: 'small-font', severity: 'warning', message: `Text as small as ${Math.min(...small)} pt (minimum ${MIN_FONT_PT} pt for slides).`, location: where })
    for (const text of [s.title ?? '', ...s.paragraphs]) if (text) out.push(...textFindings(text, where))
    if (s.title) {
      const key = s.title.trim().toLowerCase()
      const prev = titles.get(key)
      if (prev !== undefined)
        out.push({ rule: 'duplicate-title', severity: 'info', message: `Same title as slide ${prev}: "${s.title}".`, location: where })
      else titles.set(key, s.index)
    }
  }
  if (!deck.slides.length) out.push({ rule: 'empty', severity: 'error', message: 'The presentation has no slides.', location: 'Deck' })
  return out
}

// ---------- scoring ----------

export const PENALTY: Record<Severity, number> = { error: 10, warning: 4, info: 1 }

export function runChecks(model: ArtifactModel): Finding[] {
  const findings = model.kind === 'docx' ? checkDocx(model) : model.kind === 'xlsx' ? checkXlsx(model) : checkPptx(model)
  const order: Record<Severity, number> = { error: 0, warning: 1, info: 2 }
  return findings.sort((a, b) => order[a.severity] - order[b.severity])
}

export function score(findings: Finding[]): { score: number; grade: string } {
  const s = Math.max(0, 100 - findings.reduce((n, f) => n + PENALTY[f.severity], 0))
  const grade = s >= 90 ? 'A' : s >= 75 ? 'B' : s >= 60 ? 'C' : s >= 40 ? 'D' : 'F'
  return { score: s, grade }
}
