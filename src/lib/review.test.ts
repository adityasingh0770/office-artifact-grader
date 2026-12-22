// @vitest-environment jsdom
import type Anthropic from '@anthropic-ai/sdk'
import { describe, expect, it, vi } from 'vitest'
import { runChecks, score } from './checks'
import { reviewArtifact } from './claude'
import { parseArtifact } from './parse'
import { markdownReport, toPlainText } from './report'
import { sampleFile } from './samples'

const fake = (reply: object) => {
  const create = vi.fn().mockResolvedValue(reply)
  return { client: { beta: { messages: { create } } } as unknown as Anthropic, create }
}
const good = {
  summary: 'Useful draft with leftover gaps.',
  scores: { accuracy: 3, completeness: 2, structure: 3, tone: 2 },
  issues: [{ severity: 'major', location: 'Paragraph 6', issue: 'Budget missing', suggestion: 'State the pilot cost.' }],
}

describe('reviewArtifact', () => {
  it('sends the text and findings, and validates the structured reply', async () => {
    const model = await parseArtifact(await sampleFile('xlsx'))
    const findings = runChecks(model)
    const { client, create } = fake({ stop_reason: 'end_turn', content: [{ type: 'text', text: JSON.stringify(good) }] })
    const review = await reviewArtifact(client, { fileName: 'm.xlsx', model, findings, purpose: 'Quarterly sales model' })
    expect(review.scores.completeness).toBe(2)
    const req = create.mock.calls[0][0]
    expect(req.model).toBe('claude-opus-5-5')
    expect(req.output_config.format.type).toBe('json_schema')
    expect(req.messages[0].content).toContain('Quarterly sales model')
    expect(req.messages[0].content).toContain('Sales!E5')
    expect(req.messages[0].content).toContain('D2=6000 (=B2*C2)')
  })

  it('rejects out-of-range scores and refusals', async () => {
    const model = await parseArtifact(await sampleFile('pptx'))
    const bad = { ...good, scores: { ...good.scores, tone: 9 } }
    await expect(
      reviewArtifact(fake({ stop_reason: 'end_turn', content: [{ type: 'text', text: JSON.stringify(bad) }] }).client, { fileName: 'd', model, findings: [], purpose: '' }),
    ).rejects.toThrow('schema')
    await expect(
      reviewArtifact(fake({ stop_reason: 'refusal', content: [] }).client, { fileName: 'd', model, findings: [], purpose: '' }),
    ).rejects.toThrow('declined')
  })
})

describe('report', () => {
  it('renders headings as markdown and escapes table pipes', async () => {
    const model = await parseArtifact(await sampleFile('docx'))
    expect(toPlainText(model)).toContain('# Overview')
    const findings = runChecks(model)
    const md = markdownReport({ fileName: 'p.docx', model, findings, ...score(findings), review: null })
    expect(md).toContain('# Quality report: p.docx')
    expect(md.split('\n').filter((l) => l.startsWith('| error')).length).toBe(findings.filter((f) => f.severity === 'error').length)
  })
})
