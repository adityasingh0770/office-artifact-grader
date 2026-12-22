export type Kind = 'docx' | 'xlsx' | 'pptx'

export interface DocParagraph {
  text: string
  style: string | null
  /** 1-9 for headings, 0 for the document title, null for body text */
  headingLevel: number | null
  isList: boolean
}

export interface DocxModel {
  kind: 'docx'
  paragraphs: DocParagraph[]
  tableCount: number
}

export interface Cell {
  ref: string
  row: number
  col: number
  /** displayed / cached value as text, '' when absent */
  value: string
  type: 'number' | 'string' | 'boolean' | 'error' | 'empty'
  /** formula text without '=', '' for a shared-formula member, null when the cell has no formula */
  formula: string | null
  /** shared formulas: index of the group, so members are known to be consistent */
  sharedIndex: string | null
}

export interface Sheet {
  name: string
  cells: Cell[]
}

export interface XlsxModel {
  kind: 'xlsx'
  sheets: Sheet[]
}

export interface Slide {
  index: number
  title: string | null
  paragraphs: string[]
  /** font sizes found on the slide, in points */
  fontSizes: number[]
  pictureCount: number
}

export interface PptxModel {
  kind: 'pptx'
  slides: Slide[]
}

export type ArtifactModel = DocxModel | XlsxModel | PptxModel

export type Severity = 'error' | 'warning' | 'info'

export interface Finding {
  rule: string
  severity: Severity
  message: string
  location: string
}
