import { useState } from 'react'
import './App.css'
import { runChecks, score } from './lib/checks'
import type { ArtifactModel, Finding, Kind, Severity } from './lib/model'
import { ParseError, parseArtifact } from './lib/parse'
import { DIMENSIONS, DIMENSION_LABELS, markdownReport, summarizeModel, toPlainText, type Review } from './lib/report'
import { SAMPLE_NAMES, sampleFile } from './lib/samples'

interface Result {
  fileName: string
  model: ArtifactModel
  findings: Finding[]
  score: number
  grade: string
}

const SEVERITIES: Severity[] = ['error', 'warning', 'info']
const KIND_LABEL: Record<Kind, string> = { docx: 'Word', xlsx: 'Excel', pptx: 'PowerPoint' }

function download(name: string, content: string, type: string) {
  const url = URL.createObjectURL(new Blob([content], { type }))
  const a = Object.assign(document.createElement('a'), { href: url, download: name })
  a.click()
  URL.revokeObjectURL(url)
}

export default function App() {
  const [result, setResult] = useState<Result | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const [dragging, setDragging] = useState(false)
  const [show, setShow] = useState<Record<Severity, boolean>>({ error: true, warning: true, info: true })
  const [apiKey, setApiKey] = useState('')
  const [purpose, setPurpose] = useState('')
  const [review, setReview] = useState<Review | null>(null)
  const [reviewing, setReviewing] = useState(false)
  const [reviewError, setReviewError] = useState<string | null>(null)

  async function grade(fileName: string, data: ArrayBuffer | Uint8Array) {
    setBusy(true)
    setError(null)
    setReview(null)
    setReviewError(null)
    try {
      const model = await parseArtifact(data)
      const findings = runChecks(model)
      setResult({ fileName, model, findings, ...score(findings) })
    } catch (err) {
      setResult(null)
      setError(err instanceof ParseError ? err.message : `Could not read the file: ${err instanceof Error ? err.message : String(err)}`)
    } finally {
      setBusy(false)
    }
  }

  const onFile = async (file: File | undefined) => {
    if (!file) return
    if (file.size > 50 * 1024 * 1024) return setError('Files over 50 MB are not supported.')
    await grade(file.name, await file.arrayBuffer())
  }

  async function runReview() {
    if (!result || !apiKey) return
    setReviewing(true)
    setReviewError(null)
    try {
      const lib = await import('./lib/claude')
      try {
        setReview(await lib.reviewArtifact(lib.makeClient(apiKey), { ...result, purpose }))
      } catch (err) {
        setReviewError(lib.describeError(err))
      }
    } catch {
      setReviewError('Could not load the Claude client.')
    } finally {
      setReviewing(false)
    }
  }

  const visible = result?.findings.filter((f) => show[f.severity]) ?? []
  const count = (s: Severity) => result?.findings.filter((f) => f.severity === s).length ?? 0
  const base = result?.fileName.replace(/\.[^.]+$/, '') ?? 'report'

  return (
    <div className="app">
      <header>
        <h1>Office Artifact Grader</h1>
        <span className="who">Checks AI-generated Word, Excel and PowerPoint files before they ship</span>
      </header>

      <label
        className={`drop${dragging ? ' over' : ''}`}
        onDragOver={(e) => { e.preventDefault(); setDragging(true) }}
        onDragLeave={() => setDragging(false)}
        onDrop={(e) => { e.preventDefault(); setDragging(false); onFile(e.dataTransfer.files[0]) }}
      >
        <input type="file" accept=".docx,.xlsx,.pptx" onChange={(e) => { onFile(e.target.files?.[0]); e.target.value = '' }} />
        <strong>{busy ? 'Reading…' : 'Drop a .docx, .xlsx or .pptx here, or click to choose'}</strong>
        <span className="hint">The file is read in your browser and is not uploaded anywhere.</span>
      </label>

      <div className="row samples">
        <span className="hint">Or try a sample with planted problems:</span>
        {(Object.keys(SAMPLE_NAMES) as Kind[]).map((k) => (
          <button key={k} type="button" onClick={async () => grade(SAMPLE_NAMES[k], await sampleFile(k))}>
            {KIND_LABEL[k]} sample
          </button>
        ))}
      </div>

      {error && <p className="error card">{error}</p>}

      {result && (
        <>
          <section className="card summary">
            <div className={`grade g-${result.grade}`} aria-label={`Score ${result.score} out of 100`}>
              <b>{result.score}</b>
              <span>grade {result.grade}</span>
            </div>
            <div>
              <div className="eyebrow">{KIND_LABEL[result.model.kind]} · {summarizeModel(result.model)}</div>
              <h2>{result.fileName}</h2>
              <div className="row">
                {SEVERITIES.map((s) => (
                  <label key={s} className={`chip ${s}`}>
                    <input type="checkbox" checked={show[s]} onChange={(e) => setShow({ ...show, [s]: e.target.checked })} />
                    {count(s)} {s === 'info' ? 'notes' : `${s}s`}
                  </label>
                ))}
              </div>
            </div>
            <div className="actions">
              <button type="button" onClick={() => download(`${base}-report.md`, markdownReport({ ...result, review }), 'text/markdown')}>
                Report (Markdown)
              </button>
              <button
                type="button"
                onClick={() => download(`${base}-report.json`, JSON.stringify({ file: result.fileName, kind: result.model.kind, score: result.score, grade: result.grade, findings: result.findings, review }, null, 2), 'application/json')}
              >
                Report (JSON)
              </button>
            </div>
          </section>

          <section className="card">
            <h3>Automated checks</h3>
            {result.findings.length === 0 ? (
              <p className="ok">No problems found by the automated checks.</p>
            ) : (
              <table className="findings">
                <thead>
                  <tr><th>Severity</th><th>Where</th><th>Finding</th><th>Rule</th></tr>
                </thead>
                <tbody>
                  {visible.map((f, i) => (
                    <tr key={i}>
                      <td><span className={`sev ${f.severity}`}>{f.severity}</span></td>
                      <td className="loc">{f.location}</td>
                      <td>{f.message}</td>
                      <td className="rule">{f.rule}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </section>

          <section className="card review">
            <h3>Claude review <span className="hint">(optional: what rules can't catch)</span></h3>
            <div className="grid2">
              <label>
                What is this file for?
                <input type="text" value={purpose} onChange={(e) => setPurpose(e.target.value)} placeholder="e.g. Pilot proposal for a clinic's operations manager" />
              </label>
              <label>
                Anthropic API key (kept in memory for this tab only)
                <input type="password" autoComplete="off" value={apiKey} onChange={(e) => setApiKey(e.target.value.trim())} placeholder="sk-ant-…" />
              </label>
            </div>
            <div className="actions">
              <button type="button" className="primary" disabled={!apiKey || reviewing} onClick={runReview}>
                {reviewing ? 'Reviewing…' : 'Review with Claude'}
              </button>
              {reviewError && <span className="error">{reviewError}</span>}
            </div>
            {review && (
              <div className="review-out">
                <p>{review.summary}</p>
                <div className="stats">
                  {DIMENSIONS.map((d) => (
                    <div key={d}>
                      <b>{review.scores[d]}/5</b>
                      <span>{DIMENSION_LABELS[d]}</span>
                    </div>
                  ))}
                </div>
                {review.issues.length > 0 && (
                  <table className="findings">
                    <thead>
                      <tr><th>Severity</th><th>Where</th><th>Issue</th><th>Suggested fix</th></tr>
                    </thead>
                    <tbody>
                      {review.issues.map((i, n) => (
                        <tr key={n}>
                          <td><span className={`sev ${i.severity === 'major' ? 'error' : 'warning'}`}>{i.severity}</span></td>
                          <td className="loc">{i.location}</td>
                          <td>{i.issue}</td>
                          <td>{i.suggestion}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            )}
          </section>

          <details className="card">
            <summary>Extracted content</summary>
            <pre>{toPlainText(result.model)}</pre>
          </details>
        </>
      )}
    </div>
  )
}
