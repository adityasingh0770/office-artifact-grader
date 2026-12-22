import JSZip from 'jszip'
import type { Cell, DocParagraph, DocxModel, Kind, PptxModel, Sheet, Slide, XlsxModel, ArtifactModel } from './model'

export class ParseError extends Error {}

const xml = (text: string): Document => {
  const doc = new DOMParser().parseFromString(text, 'application/xml')
  if (doc.getElementsByTagName('parsererror').length) throw new ParseError('The file contains malformed XML.')
  return doc
}

/** Elements by local name, ignoring namespace prefixes (OOXML prefixes are conventional, not fixed). */
const els = (root: Document | Element, name: string): Element[] =>
  [...root.getElementsByTagName('*')].filter((e) => e.localName === name)
const first = (root: Document | Element, name: string): Element | undefined => els(root, name)[0]
const attr = (el: Element | undefined, name: string): string | null => {
  if (!el) return null
  for (const a of el.attributes) if (a.localName === name) return a.value
  return null
}

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** The r:id relationship attribute (a <p:sldId> also has a plain numeric id, so localName alone is ambiguous). */
const relId = (el: Element): string =>
  [...el.attributes].find((a) => a.localName === 'id' && a.namespaceURI === REL_NS)?.value ?? ''

async function read(zip: JSZip, path: string): Promise<Document | null> {
  const file = zip.file(path)
  return file ? xml(await file.async('string')) : null
}

/** Resolves a relationship target relative to the part that owns the .rels file. */
function resolveTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const parts = baseDir.split('/').filter(Boolean)
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop()
    else if (seg !== '.') parts.push(seg)
  }
  return parts.join('/')
}

async function relationships(zip: JSZip, relsPath: string, baseDir: string): Promise<Map<string, string>> {
  const doc = await read(zip, relsPath)
  const map = new Map<string, string>()
  if (!doc) return map
  for (const r of els(doc, 'Relationship')) {
    const id = attr(r, 'Id')
    const target = attr(r, 'Target')
    if (id && target && attr(r, 'TargetMode') !== 'External') map.set(id, resolveTarget(baseDir, target))
  }
  return map
}

export function detectKind(zip: JSZip): Kind {
  if (zip.file('word/document.xml')) return 'docx'
  if (zip.file('xl/workbook.xml')) return 'xlsx'
  if (zip.file('ppt/presentation.xml')) return 'pptx'
  throw new ParseError('This is not a Word, Excel or PowerPoint file (.docx, .xlsx or .pptx).')
}

export async function parseArtifact(data: ArrayBuffer | Uint8Array): Promise<ArtifactModel> {
  let zip: JSZip
  try {
    zip = await JSZip.loadAsync(data)
  } catch {
    throw new ParseError('Could not open the file. Old binary formats (.doc, .xls, .ppt) are not supported.')
  }
  const kind = detectKind(zip)
  if (kind === 'docx') return parseDocx(zip)
  if (kind === 'xlsx') return parseXlsx(zip)
  return parsePptx(zip)
}

// ---------- Word ----------

const runText = (p: Element) =>
  els(p, 't')
    .filter((t) => t.parentElement?.localName === 'r' || t.parentElement?.localName === 'ins')
    .map((t) => t.textContent ?? '')
    .join('')

function headingLevel(style: string | null): number | null {
  if (!style) return null
  if (/^title$/i.test(style)) return 0
  const m = /^heading\s*([1-9])$/i.exec(style)
  return m ? Number(m[1]) : null
}

async function parseDocx(zip: JSZip): Promise<DocxModel> {
  const doc = await read(zip, 'word/document.xml')
  if (!doc) throw new ParseError('word/document.xml is missing.')
  const body = first(doc, 'body')
  if (!body) throw new ParseError('The document has no body.')
  const inTable = (p: Element) => {
    for (let e = p.parentElement; e && e !== body; e = e.parentElement) if (e.localName === 'tc') return true
    return false
  }
  // table cells are checked as part of their table, not as body paragraphs (empty cells are normal)
  const paragraphs: DocParagraph[] = els(body, 'p')
    .filter((p) => !inTable(p))
    .map((p) => {
      const style = attr(first(p, 'pStyle'), 'val')
      return {
        text: runText(p),
        style,
        headingLevel: headingLevel(style),
        isList: first(p, 'numPr') !== undefined || /^list/i.test(style ?? ''),
      }
    })
  return { kind: 'docx', paragraphs, tableCount: els(body, 'tbl').length }
}

// ---------- Excel ----------

export function splitRef(ref: string): { col: number; row: number } {
  const m = /^([A-Z]+)(\d+)$/.exec(ref.replace(/\$/g, ''))
  if (!m) throw new ParseError(`Bad cell reference "${ref}"`)
  let col = 0
  for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64)
  return { col, row: Number(m[2]) }
}

async function parseXlsx(zip: JSZip): Promise<XlsxModel> {
  const workbook = await read(zip, 'xl/workbook.xml')
  if (!workbook) throw new ParseError('xl/workbook.xml is missing.')
  const rels = await relationships(zip, 'xl/_rels/workbook.xml.rels', 'xl')
  const sst = await read(zip, 'xl/sharedStrings.xml')
  const shared = sst ? els(sst, 'si').map((si) => els(si, 't').map((t) => t.textContent ?? '').join('')) : []

  const sheets: Sheet[] = []
  for (const s of els(workbook, 'sheet')) {
    const name = attr(s, 'name') ?? 'Sheet'
    const path = rels.get(relId(s))
    const doc = path ? await read(zip, path) : null
    if (!doc) {
      sheets.push({ name, cells: [] })
      continue
    }
    const cells: Cell[] = []
    for (const c of els(doc, 'c')) {
      const ref = attr(c, 'r')
      if (!ref) continue
      const { row, col } = splitRef(ref)
      const t = attr(c, 't')
      const f = first(c, 'f')
      const v = first(c, 'v')?.textContent ?? ''
      let value = v
      let type: Cell['type'] = 'number'
      if (t === 's') {
        value = shared[Number(v)] ?? ''
        type = 'string'
      } else if (t === 'inlineStr') {
        value = els(c, 't').map((x) => x.textContent ?? '').join('')
        type = 'string'
      } else if (t === 'str') type = 'string'
      else if (t === 'b') type = 'boolean'
      else if (t === 'e') type = 'error'
      if (value === '' && !f) type = 'empty'
      cells.push({
        ref,
        row,
        col,
        value,
        type,
        // shared-formula members carry no text of their own, so '' still means "has a formula"
        formula: f ? (f.textContent ?? '') : null,
        sharedIndex: f && attr(f, 't') === 'shared' ? attr(f, 'si') : null,
      })
    }
    sheets.push({ name, cells })
  }
  return { kind: 'xlsx', sheets }
}

// ---------- PowerPoint ----------

async function parsePptx(zip: JSZip): Promise<PptxModel> {
  const pres = await read(zip, 'ppt/presentation.xml')
  if (!pres) throw new ParseError('ppt/presentation.xml is missing.')
  const rels = await relationships(zip, 'ppt/_rels/presentation.xml.rels', 'ppt')
  const slides: Slide[] = []
  let index = 0
  for (const id of els(pres, 'sldId')) {
    index++
    const path = rels.get(relId(id))
    const doc = path ? await read(zip, path) : null
    if (!doc) continue
    let title: string | null = null
    const paragraphs: string[] = []
    for (const sp of els(doc, 'sp')) {
      const phType = attr(first(sp, 'ph'), 'type')
      const texts = els(sp, 'p')
        .map((p) => els(p, 't').map((t) => t.textContent ?? '').join('').trim())
        .filter(Boolean)
      if ((phType === 'title' || phType === 'ctrTitle') && title === null) title = texts.join(' ') || null
      else paragraphs.push(...texts)
    }
    const fontSizes = els(doc, 'rPr')
      .map((r) => attr(r, 'sz'))
      .filter((s): s is string => s !== null)
      .map((s) => Number(s) / 100)
    slides.push({ index, title, paragraphs, fontSizes, pictureCount: els(doc, 'pic').length })
  }
  return { kind: 'pptx', slides }
}
