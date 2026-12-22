// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { runChecks, score, toRelative } from './checks'
import type { DocxModel, Finding, PptxModel, XlsxModel } from './model'
import { ParseError, parseArtifact, splitRef } from './parse'
import { buildDocx, buildPptx, buildXlsx, sampleFile } from './samples'

const rules = (f: Finding[]) => f.map((x) => x.rule)
const at = (f: Finding[], rule: string) => f.filter((x) => x.rule === rule).map((x) => x.location)

describe('cell references', () => {
  it('splits A1 refs into column/row numbers', () => {
    expect(splitRef('A1')).toEqual({ col: 1, row: 1 })
    expect(splitRef('$AB$12')).toEqual({ col: 28, row: 12 })
  })

  it('normalises formulas relative to their cell', () => {
    expect(toRelative('B2*C2', { row: 2, col: 4 })).toBe(toRelative('B3*C3', { row: 3, col: 4 }))
    expect(toRelative('B6*C5', { row: 6, col: 4 })).not.toBe(toRelative('B2*C2', { row: 2, col: 4 }))
    // absolute parts stay fixed, function names are untouched
    expect(toRelative('D2/D$7', { row: 2, col: 5 })).toBe('R[0]C[-1]/R7C[-1]')
    expect(toRelative('LOG10(A1)', { row: 1, col: 2 })).toBe('LOG10(R[0]C[-1])')
  })
})

describe('Word checks', () => {
  it('finds the planted problems in the sample proposal', async () => {
    const model = (await parseArtifact(await sampleFile('docx'))) as DocxModel
    expect(model.kind).toBe('docx')
    expect(model.paragraphs[1].headingLevel).toBe(0)
    const f = runChecks(model)
    expect(rules(f)).toEqual(expect.arrayContaining(['ai-chatter', 'placeholder', 'broken-field', 'heading-skip', 'empty-paragraphs', 'duplicate-paragraph']))
    expect(at(f, 'heading-skip')).toEqual(['Paragraph 5'])
    expect(at(f, 'duplicate-paragraph')).toEqual(['Paragraph 12'])
  })

  it('passes a clean document', async () => {
    const f = runChecks(await parseArtifact(await buildDocx([
      { text: 'Report', style: 'Heading1' },
      { text: 'Revenue rose 12% in March after the new pricing went live.' },
      { text: 'Details', style: 'Heading2' },
      { text: 'Most of the growth came from repeat customers.' },
      { text: 'Key drivers', style: 'ListBullet' },
    ], [[['Region', 'Growth'], ['', ''], ['', '']]])))
    // empty table cells are not "empty paragraphs"
    expect(f).toEqual([])
    expect(score(f)).toEqual({ score: 100, grade: 'A' })
  })
})

describe('Excel checks', () => {
  it('finds errors, text numbers, inconsistent and hard-coded cells', async () => {
    const model = (await parseArtifact(await sampleFile('xlsx'))) as XlsxModel
    expect(model.sheets.map((s) => s.name)).toEqual(['Sales', 'Notes'])
    const f = runChecks(model)
    expect(at(f, 'error-value')).toEqual(['Sales!E5'])
    expect(at(f, 'number-as-text')).toEqual(['Sales!B4'])
    expect(at(f, 'inconsistent-formula').sort()).toEqual(['Sales!D6', 'Sales!E5'])
    expect(at(f, 'hardcoded-value')).toEqual(['Sales!D4'])
    expect(at(f, 'empty-sheet')).toEqual(['Notes'])
  })

  it('treats shared formulas as consistent and flags missing results', async () => {
    const f = runChecks(await parseArtifact(await buildXlsx([{
      name: 'S',
      rows: [
        [1, { f: 'A1*2', si: '0', v: 2 }],
        [2, { f: '', si: '0', shared: true, v: 4 }],
        [3, { f: '', si: '0', shared: true, v: 6 }],
        [4, { f: 'A4*2' }],
      ],
    }])))
    expect(rules(f)).toEqual(['not-calculated'])
    expect(f[0].message).toContain('1 formula(s)')
  })
})

describe('PowerPoint checks', () => {
  it('finds the planted problems in the sample deck', async () => {
    const model = (await parseArtifact(await sampleFile('pptx'))) as PptxModel
    expect(model.slides).toHaveLength(6)
    expect(model.slides[0].title).toBe('Clinic Queue App')
    const f = runChecks(model)
    expect(at(f, 'small-font')).toEqual(['Slide 2'])
    expect(at(f, 'missing-title')).toEqual(['Slide 3'])
    expect(at(f, 'too-many-bullets')).toEqual(['Slide 3'])
    expect(at(f, 'empty-slide')).toEqual(['Slide 5'])
    expect(at(f, 'duplicate-title')).toEqual(['Slide 6'])
    expect(at(f, 'ai-chatter')).toEqual(['Slide 6'])
    expect(at(f, 'placeholder')).toEqual(['Slide 4'])
  })

  it('accepts a tidy deck', async () => {
    const f = runChecks(await parseArtifact(await buildPptx([
      { title: 'Q3 results', bullets: ['Revenue up 12%', 'Churn down to 3%'], fontPt: 24 },
      { title: 'Next steps', pictures: 1 },
    ])))
    expect(f).toEqual([])
  })
})

describe('parseArtifact', () => {
  it('rejects non-Office files with a clear message', async () => {
    await expect(parseArtifact(new TextEncoder().encode('hello'))).rejects.toBeInstanceOf(ParseError)
    const zip = new JSZip()
    zip.file('readme.txt', 'x')
    await expect(parseArtifact(await zip.generateAsync({ type: 'uint8array' }))).rejects.toThrow('not a Word, Excel or PowerPoint')
  })
})

describe('score', () => {
  it('subtracts weighted penalties and never goes below zero', () => {
    const mk = (severity: Finding['severity']): Finding => ({ rule: 'r', severity, message: '', location: '' })
    expect(score([mk('error'), mk('warning'), mk('info')]).score).toBe(85)
    expect(score(Array(20).fill(mk('error')))).toEqual({ score: 0, grade: 'F' })
  })
})
