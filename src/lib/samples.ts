import JSZip from 'jszip'
import type { Kind } from './model'

/**
 * Builds small Office files in memory with typical AI-generation mistakes planted in them.
 * They contain only the parts this grader reads, so they are test fixtures rather than
 * files to open in Office.
 */

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'

const rels = (items: [string, string][]) =>
  `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${PKG}">${items
    .map(([id, target]) => `<Relationship Id="${id}" Type="x" Target="${target}"/>`)
    .join('')}</Relationships>`

export interface DocPara {
  text: string
  style?: string
  list?: boolean
}

export function docxXml(paras: DocPara[], tables: string[][][] = []): string {
  const tableXml = tables
    .map((rows) => `<w:tbl>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:p>${c ? `<w:r><w:t>${esc(c)}</w:t></w:r>` : ''}</w:p></w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`)
    .join('')
  const body = paras
    .map((p) => {
      const pPr =
        p.style || p.list
          ? `<w:pPr>${p.style ? `<w:pStyle w:val="${p.style}"/>` : ''}${p.list ? '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' : ''}</w:pPr>`
          : ''
      return `<w:p>${pPr}${p.text ? `<w:r><w:t xml:space="preserve">${esc(p.text)}</w:t></w:r>` : ''}</w:p>`
    })
    .join('')
  return `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W}"><w:body>${body}${tableXml}</w:body></w:document>`
}

export async function buildDocx(paras: DocPara[], tables: string[][][] = []): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
  zip.file('_rels/.rels', rels([['rId1', 'word/document.xml']]))
  zip.file('word/document.xml', docxXml(paras, tables))
  return zip.generateAsync({ type: 'uint8array' })
}

export type XCell = string | number | { f: string; v?: number | string; t?: 'e' | 'str'; si?: string; shared?: boolean }

const colName = (n: number) => {
  let s = ''
  for (let x = n; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s
  return s
}

export function sheetXml(rows: XCell[][]): string {
  const body = rows
    .map((row, r) => {
      const cells = row
        .map((cell, c) => {
          const ref = `${colName(c + 1)}${r + 1}`
          if (typeof cell === 'number') return `<c r="${ref}"><v>${cell}</v></c>`
          if (typeof cell === 'string') return cell === '' ? '' : `<c r="${ref}" t="inlineStr"><is><t>${esc(cell)}</t></is></c>`
          const t = cell.t ? ` t="${cell.t}"` : ''
          const fAttr = cell.si !== undefined ? ` t="shared" si="${cell.si}"${cell.shared ? '' : ` ref="${ref}"`}` : ''
          const fText = cell.shared ? '' : esc(cell.f)
          return `<c r="${ref}"${t}><f${fAttr}>${fText}</f>${cell.v !== undefined ? `<v>${esc(String(cell.v))}</v>` : ''}</c>`
        })
        .join('')
      return `<row r="${r + 1}">${cells}</row>`
    })
    .join('')
  return `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="${S}"><sheetData>${body}</sheetData></worksheet>`
}

export async function buildXlsx(sheets: { name: string; rows: XCell[][] }[]): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
  zip.file('_rels/.rels', rels([['rId1', 'xl/workbook.xml']]))
  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="${S}" xmlns:r="${R}"><sheets>${sheets
      .map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
      .join('')}</sheets></workbook>`,
  )
  zip.file('xl/_rels/workbook.xml.rels', rels(sheets.map((_, i) => [`rId${i + 1}`, `worksheets/sheet${i + 1}.xml`])))
  sheets.forEach((s, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s.rows)))
  return zip.generateAsync({ type: 'uint8array' })
}

export interface SlideSpec {
  title?: string
  bullets?: string[]
  fontPt?: number
  pictures?: number
}

export function slideXml(s: SlideSpec): string {
  const run = (t: string) => `<a:p><a:r><a:rPr lang="en-US"${s.fontPt ? ` sz="${s.fontPt * 100}"` : ''}/><a:t>${esc(t)}</a:t></a:r></a:p>`
  const title = s.title
    ? `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:txBody>${run(s.title)}</p:txBody></p:sp>`
    : ''
  const body = s.bullets?.length
    ? `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:txBody>${s.bullets.map(run).join('')}</p:txBody></p:sp>`
    : ''
  const pics = Array.from({ length: s.pictures ?? 0 }, (_, i) => `<p:pic><p:nvPicPr><p:cNvPr id="${10 + i}" name="Picture"/></p:nvPicPr></p:pic>`).join('')
  return `<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="${P}" xmlns:a="${A}"><p:cSld><p:spTree>${title}${body}${pics}</p:spTree></p:cSld></p:sld>`
}

export async function buildPptx(slides: SlideSpec[]): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
  zip.file('_rels/.rels', rels([['rId1', 'ppt/presentation.xml']]))
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="${P}" xmlns:r="${R}"><p:sldIdLst>${slides
      .map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`)
      .join('')}</p:sldIdLst></p:presentation>`,
  )
  zip.file('ppt/_rels/presentation.xml.rels', rels(slides.map((_, i) => [`rId${i + 1}`, `slides/slide${i + 1}.xml`])))
  slides.forEach((s, i) => zip.file(`ppt/slides/slide${i + 1}.xml`, slideXml(s)))
  return zip.generateAsync({ type: 'uint8array' })
}

// ---------- the demo files ----------

export const SAMPLE_NAMES: Record<Kind, string> = {
  docx: 'ai-draft-project-proposal.docx',
  xlsx: 'ai-generated-sales-model.xlsx',
  pptx: 'ai-generated-pitch-deck.pptx',
}

export function sampleFile(kind: Kind): Promise<Uint8Array> {
  if (kind === 'docx')
    return buildDocx([
      { text: "Certainly! Here is the revised project proposal you requested.", style: undefined },
      { text: 'Project Proposal: Clinic Queue App', style: 'Title' },
      { text: 'Overview', style: 'Heading1' },
      { text: 'The app reduces waiting-room crowding by showing patients their live queue position and an estimated wait time on their phone.' },
      { text: 'Budget', style: 'Heading3' },
      { text: 'The pilot will cost [insert amount] and run for TBD weeks at [Clinic Name].' },
      { text: 'Timeline', style: 'Heading2' },
      { text: 'Development is planned over eight weeks, as shown in Error! Reference source not found.' },
      { text: '' },
      { text: '' },
      { text: '' },
      { text: 'The app reduces waiting-room crowding by showing patients their live queue position and an estimated wait time on their phone.' },
      { text: 'I hope this helps! Let me know if you would like any changes.' },
    ])
  if (kind === 'xlsx')
    return buildXlsx([
      {
        name: 'Sales',
        rows: [
          ['Region', 'Units', 'Price', 'Revenue', 'Share'],
          ['North', 120, 50, { f: 'B2*C2', v: 6000 }, { f: 'D2/D$7', v: 0.4 }],
          ['South', 80, 50, { f: 'B3*C3', v: 4000 }, { f: 'D3/D$7', v: 0.27 }],
          ['East', '95', 50, 4750, { f: 'D4/D$7', v: 0.32 }],
          ['West', 30, 50, { f: 'B5*C5', v: 1500 }, { f: 'D5/D6', v: '#DIV/0!', t: 'e' }],
          ['Central', 0, 50, { f: 'B6*C5', v: 0 }, { f: 'D6/D$7', v: 0 }],
          ['Total', { f: 'SUM(B2:B6)', v: 230 }, '', { f: 'SUM(D2:D6)', v: 16250 }, ''],
        ],
      },
      { name: 'Notes', rows: [] },
    ])
  return buildPptx([
    { title: 'Clinic Queue App', bullets: ['Pitch for the Q3 pilot'], fontPt: 28 },
    {
      title: 'The problem',
      bullets: [
        'Patients wait an average of 47 minutes in crowded waiting rooms without knowing their position in the queue, which leads to frustration, walk-outs and repeated questions at the reception desk throughout the day.',
        'Receptionists spend a large part of every shift answering the same "how long?" question instead of handling registrations, billing and calls.',
        'Clinics have no data on wait times, so they cannot plan doctor schedules around peaks.',
      ],
      fontPt: 11,
    },
    { bullets: ['Live queue position', 'Wait estimate', 'English + Hindi', 'Priority patients', 'No-show handling', 'SMS alerts', 'Doctor dashboard', 'Reception view', 'Analytics'], fontPt: 18 },
    { title: 'Pricing', bullets: ['₹[insert price] per clinic per month'], fontPt: 24 },
    {},
    { title: 'The problem', bullets: ['As an AI language model, I cannot verify these market figures.'], fontPt: 20 },
  ])
}
