import type { ArtifactModel, Finding } from './model'

export interface Review {
  summary: string
  scores: Record<ReviewDimension, number>
  issues: { severity: 'major' | 'minor'; location: string; issue: string; suggestion: string }[]
}

export const DIMENSIONS = ['accuracy', 'completeness', 'structure', 'tone'] as const
export type ReviewDimension = (typeof DIMENSIONS)[number]
export const DIMENSION_LABELS: Record<ReviewDimension, string> = {
  accuracy: 'Accuracy & internal consistency',
  completeness: 'Completeness for the stated purpose',
  structure: 'Structure & formatting',
  tone: 'Tone & audience fit',
}

const MAX_CHARS = 60_000

/** A readable plain-text rendering of the file, used for the Claude review and the report. */
export function toPlainText(model: ArtifactModel): string {
  let out: string
  if (model.kind === 'docx') {
    out = model.paragraphs
      .filter((p) => p.text.trim())
      .map((p) => (p.headingLevel !== null ? `${'#'.repeat(Math.max(1, p.headingLevel))} ${p.text}` : p.isList ? `- ${p.text}` : p.text))
      .join('\n\n')
  } else if (model.kind === 'xlsx') {
    out = model.sheets
      .map((s) => {
        const rows = new Map<number, string[]>()
        for (const c of s.cells) {
          if (c.type === 'empty') continue
          if (!rows.has(c.row)) rows.set(c.row, [])
          rows.get(c.row)!.push(`${c.ref}=${c.value}${c.formula ? ` (=${c.formula})` : ''}`)
        }
        const body = [...rows.entries()].sort((a, b) => a[0] - b[0]).map(([, cells]) => cells.join(' | '))
        return `## Sheet: ${s.name}\n${body.join('\n') || '(empty)'}`
      })
      .join('\n\n')
  } else {
    out = model.slides
      .map((s) => `## Slide ${s.index}: ${s.title ?? '(no title)'}\n${s.paragraphs.map((p) => `- ${p}`).join('\n')}`)
      .join('\n\n')
  }
  return out.length > MAX_CHARS ? `${out.slice(0, MAX_CHARS)}\n\n[truncated: ${out.length - MAX_CHARS} more characters]` : out
}

export function summarizeModel(model: ArtifactModel): string {
  if (model.kind === 'docx') {
    const words = model.paragraphs.reduce((n, p) => n + (p.text.trim() ? p.text.trim().split(/\s+/).length : 0), 0)
    return `${model.paragraphs.filter((p) => p.text.trim()).length} paragraphs, ${words} words, ${model.tableCount} tables`
  }
  if (model.kind === 'xlsx') {
    const cells = model.sheets.reduce((n, s) => n + s.cells.filter((c) => c.type !== 'empty').length, 0)
    const formulas = model.sheets.reduce((n, s) => n + s.cells.filter((c) => c.formula !== null).length, 0)
    return `${model.sheets.length} sheets, ${cells} filled cells, ${formulas} formulas`
  }
  return `${model.slides.length} slides`
}

const esc = (s: string) => s.replace(/\|/g, '\\|').replace(/\n/g, ' ')

export function markdownReport(args: {
  fileName: string
  model: ArtifactModel
  findings: Finding[]
  score: number
  grade: string
  review?: Review | null
}): string {
  const { fileName, model, findings, score, grade, review } = args
  const count = (s: Finding['severity']) => findings.filter((f) => f.severity === s).length
  const lines = [
    `# Quality report: ${fileName}`,
    '',
    `**Score:** ${score}/100 (grade ${grade})  `,
    `**File:** ${model.kind.toUpperCase()}, ${summarizeModel(model)}  `,
    `**Findings:** ${count('error')} errors, ${count('warning')} warnings, ${count('info')} notes`,
    '',
    '## Automated checks',
    '',
  ]
  if (!findings.length) lines.push('No problems found.')
  else {
    lines.push('| Severity | Rule | Location | Finding |', '|---|---|---|---|')
    for (const f of findings) lines.push(`| ${f.severity} | ${f.rule} | ${esc(f.location)} | ${esc(f.message)} |`)
  }
  if (review) {
    lines.push('', '## Claude review', '', review.summary, '', '| Dimension | Score (1-5) |', '|---|---|')
    for (const d of DIMENSIONS) lines.push(`| ${DIMENSION_LABELS[d]} | ${review.scores[d]} |`)
    if (review.issues.length) {
      lines.push('', '| Severity | Location | Issue | Suggested fix |', '|---|---|---|---|')
      for (const i of review.issues) lines.push(`| ${i.severity} | ${esc(i.location)} | ${esc(i.issue)} | ${esc(i.suggestion)} |`)
    }
  }
  return lines.join('\n') + '\n'
}
