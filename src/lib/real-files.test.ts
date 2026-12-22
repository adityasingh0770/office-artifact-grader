// @vitest-environment jsdom
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { runChecks } from './checks'
import type { DocxModel } from './model'
import { parseArtifact } from './parse'

// Files written by python-docx and openpyxl (see fixtures/make_fixtures.py), not by this
// project's own builders, so the parser is tested against real-world OOXML.
// vitest runs from the project root
const fixture = (name: string) => readFileSync(join(process.cwd(), 'src', 'lib', 'fixtures', name))
const at = (findings: ReturnType<typeof runChecks>, rule: string) =>
  findings.filter((f) => f.rule === rule).map((f) => f.location)

describe('real files', () => {
  it('reads a python-docx document: title, heading levels, list style, table', async () => {
    const model = (await parseArtifact(fixture('python-docx-report.docx'))) as DocxModel
    expect(model.tableCount).toBe(1)
    expect(model.paragraphs.map((p) => p.headingLevel)).toEqual([0, 1, null, 3, null, null])
    expect(model.paragraphs[5].isList).toBe(true)
    const f = runChecks(model)
    expect(at(f, 'heading-skip')).toEqual(['Paragraph 4'])
    expect(at(f, 'placeholder')).toEqual(['Paragraph 5'])
    expect(at(f, 'empty-paragraphs')).toEqual([])
  })

  it('reads an openpyxl workbook: formulas without cached values', async () => {
    const f = runChecks(await parseArtifact(fixture('openpyxl-model.xlsx')))
    expect(at(f, 'inconsistent-formula')).toEqual(['Data!D4'])
    expect(at(f, 'not-calculated')).toEqual(['Data'])
    expect(at(f, 'empty-sheet')).toEqual(['Empty'])
  })
})
