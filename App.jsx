import { useState, useRef, useCallback } from 'react'
import * as XLSX from 'xlsx'

// ─── API ──────────────────────────────────────────────────────────────────────

async function callClaude(userMessage) {
  const apiKey = import.meta.env.VITE_ANTHROPIC_API_KEY
  if (!apiKey || apiKey === 'your_api_key_here') {
    throw new Error('No API key found. Please add VITE_ANTHROPIC_API_KEY to your .env file.')
  }

  const response = await fetch('https://api.anthropic.com/v1/messages', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'x-api-key': apiKey,
      'anthropic-version': '2023-06-01',
      'anthropic-dangerous-direct-browser-access': 'true',
    },
    body: JSON.stringify({
      model: 'claude-sonnet-4-20250514',
      max_tokens: 1024,
      messages: [{ role: 'user', content: userMessage }],
    }),
  })

  if (!response.ok) {
    const err = await response.json().catch(() => ({}))
    throw new Error(err?.error?.message || 'API request failed: ' + response.status)
  }

  const data = await response.json()
  if (data.error) throw new Error(data.error.message)
  return (data.content || []).filter(b => b.type === 'text').map(b => b.text).join('\n')
}

async function researchSupplier(name) {
  const cutoffYear = new Date().getFullYear() - 2

  const msg =
    'You are a corporate sustainability analyst. Using your knowledge of publicly available ESG reports, ' +
    'CDP disclosures, GRI filings, and company sustainability pages, provide data for this company: "' + name + '"\n\n' +
    'Return ONLY a JSON object with these exact keys (no markdown, no prose, no explanation):\n' +
    '{\n' +
    '  "companyFound": true,\n' +
    '  "matchConfidence": "high",\n' +
    '  "matchNote": "",\n' +
    '  "scope1": "123,456 tCO2e or null",\n' +
    '  "scope2": "123,456 tCO2e or null",\n' +
    '  "scope3": "123,456 tCO2e or null",\n' +
    '  "reportingYear": 2023,\n' +
    '  "methodology": "GHG Protocol or null",\n' +
    '  "verificationStatus": "Third-party assured",\n' +
    '  "emissionsSourceUrl": "https://... or null",\n' +
    '  "emissionsSourceType": "Company report",\n' +
    '  "humanRightsPolicy": "Yes",\n' +
    '  "humanRightsPolicyUrl": "https://... or null",\n' +
    '  "dataOutdated": false,\n' +
    '  "notes": ""\n' +
    '}\n\n' +
    'Rules:\n' +
    '- matchConfidence: "high" (confident match), "medium" (likely match), or "low" (ambiguous/unknown company)\n' +
    '- verificationStatus: "Third-party assured", "Self-reported", or "Unknown"\n' +
    '- humanRightsPolicy: "Yes", "No", or "Not Found"\n' +
    '- Set dataOutdated to true if reportingYear is before ' + cutoffYear + '\n' +
    '- Use null for any value you cannot confirm from public sources\n' +
    '- Provide real source URLs where known'

  const raw = await callClaude(msg)
  const match = raw.match(/\{[\s\S]*\}/)
  if (!match) throw new Error('Unexpected response format from API')
  return JSON.parse(match[0])
}

// ─── Excel helpers ────────────────────────────────────────────────────────────

function parseExcel(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: 'binary' })
        const ws = wb.Sheets[wb.SheetNames[0]]
        const rows = XLSX.utils.sheet_to_json(ws, { defval: '' })
        const suppliers = rows.map((row, i) => {
          const vals = Object.values(row)
          return {
            id: i,
            name: String(row['Supplier Name'] || row['supplier_name'] || vals[0] || '').trim(),
            supplierId: String(row['Internal Supplier ID'] || row['supplier_id'] || row['ID'] || vals[1] || '').trim(),
            spend: String(row['Spend'] || row['spend'] || vals[2] || '').trim(),
          }
        }).filter(s => s.name)
        resolve(suppliers)
      } catch (err) {
        reject(err)
      }
    }
    reader.onerror = () => reject(new Error('File read failed'))
    reader.readAsBinaryString(file)
  })
}

function exportToExcel(suppliers, results) {
  const rows = suppliers.map(s => {
    const r = results[s.id] || {}
    const needsOutreach = (!r.scope1 && !r.scope2 && !r.scope3) ||
      r.humanRightsPolicy === 'Not Found' || r.matchConfidence === 'low'
    return {
      'Internal Supplier ID': s.supplierId,
      'Supplier Name': s.name,
      'Spend': s.spend,
      'Match Confidence': r.matchConfidence || 'Pending',
      'Match Note': r.matchNote || '',
      'Scope 1 (absolute)': r.scope1 || 'Not Found',
      'Scope 2 (absolute)': r.scope2 || 'Not Found',
      'Scope 3 (absolute)': r.scope3 || 'Not Found',
      'Reporting Year': r.reportingYear || 'Not Found',
      'Methodology': r.methodology || 'Unknown',
      'Verification Status': r.verificationStatus || 'Unknown',
      'Data Source Type': r.emissionsSourceType || 'Not Found',
      'Emissions Source URL': r.emissionsSourceUrl || '',
      'Data Recency Flag': r.dataOutdated ? 'Outdated — Flag for Review' : (r.reportingYear ? 'OK' : 'Unknown'),
      'Human Rights Policy': r.humanRightsPolicy || 'Not Found',
      'Human Rights Source URL': r.humanRightsPolicyUrl || '',
      'Outreach Flag': needsOutreach ? 'Flag for Manual Outreach' : '',
      'Notes': r.notes || r.error || '',
    }
  })
  const ws = XLSX.utils.json_to_sheet(rows)

  // Column widths
  ws['!cols'] = [
    { wch: 22 }, { wch: 28 }, { wch: 14 }, { wch: 16 }, { wch: 24 },
    { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 14 }, { wch: 18 },
    { wch: 20 }, { wch: 16 }, { wch: 40 }, { wch: 22 },
    { wch: 18 }, { wch: 40 }, { wch: 24 }, { wch: 40 },
  ]

  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, 'Supplier Sustainability')
  XLSX.writeFile(wb, 'supplier-sustainability-' + new Date().getFullYear() + '.xlsx')
}

function ts() {
  return new Date().toLocaleTimeString('en-US', { hour12: false })
}

// ─── Styles ───────────────────────────────────────────────────────────────────

const css = `
  @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@300;400;500&family=Libre+Baskerville:ital,wght@0,400;0,700;1,400&display=swap');

  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

  :root {
    --ink: #1a1a18;
    --paper: #f5f2eb;
    --paper2: #edeae1;
    --rule: #c8c2b4;
    --rule-dark: #a09890;
    --green: #2d6a4f;
    --green-bg: #d8f0e4;
    --amber: #92580a;
    --amber-bg: #fdf0d5;
    --red: #8b1a1a;
    --red-bg: #fce8e8;
    --blue: #1a3a5c;
    --blue-bg: #e8f0f8;
    --muted: #6b6458;
  }

  * { font-family: 'IBM Plex Mono', monospace; }

  body {
    background: var(--paper);
    color: var(--ink);
    font-size: 13px;
    line-height: 1.5;
  }

  .app {
    min-height: 100vh;
    background: var(--paper);
    background-image: repeating-linear-gradient(
      0deg, transparent, transparent 27px, var(--rule) 27px, var(--rule) 28px
    );
  }

  /* Masthead */
  .masthead {
    background: var(--ink);
    color: var(--paper);
    padding: 36px 48px 32px;
    border-bottom: 4px double #444;
  }
  .masthead-label {
    font-size: 9px;
    letter-spacing: 0.3em;
    text-transform: uppercase;
    color: #666;
    margin-bottom: 10px;
  }
  .masthead h1 {
    font-family: 'Libre Baskerville', serif;
    font-size: clamp(24px, 3.5vw, 42px);
    font-weight: 700;
    line-height: 1.1;
    margin-bottom: 12px;
  }
  .masthead h1 em { font-weight: 400; font-style: italic; }
  .masthead p { font-size: 11px; color: #888; max-width: 540px; line-height: 1.8; }

  /* API key banner */
  .api-banner {
    background: var(--amber-bg);
    border-bottom: 1px solid #e0c080;
    padding: 12px 48px;
    font-size: 11px;
    color: var(--amber);
    display: flex;
    align-items: center;
    gap: 10px;
  }
  .api-banner code {
    background: #f8e8c0;
    padding: 1px 6px;
    border-radius: 2px;
    font-size: 10px;
  }

  /* Body */
  .body { max-width: 1000px; margin: 0 auto; padding: 40px 48px 80px; }

  /* Section */
  .section { background: var(--paper); border: 1px solid var(--rule); margin-bottom: 24px; }
  .section-head {
    background: var(--paper2);
    border-bottom: 1px solid var(--rule);
    padding: 10px 18px;
    display: flex;
    align-items: center;
    gap: 12px;
  }
  .section-num {
    font-size: 9px;
    background: var(--ink);
    color: var(--paper);
    padding: 2px 7px;
    letter-spacing: 0.1em;
  }
  .section-title { font-size: 10px; letter-spacing: 0.2em; text-transform: uppercase; color: var(--muted); }
  .section-body { padding: 22px; }

  /* Upload */
  .upload-zone {
    border: 2px dashed var(--rule-dark);
    padding: 40px;
    text-align: center;
    cursor: pointer;
    position: relative;
    transition: background 0.15s, border-color 0.15s;
  }
  .upload-zone:hover, .upload-zone.over { background: var(--paper2); border-color: var(--green); }
  .upload-zone input { position: absolute; inset: 0; opacity: 0; cursor: pointer; width: 100%; height: 100%; }
  .upload-icon { font-size: 28px; margin-bottom: 12px; opacity: 0.35; }
  .upload-hint { font-size: 11px; color: var(--muted); line-height: 2; }
  .upload-hint strong { color: var(--green); font-weight: 500; }

  /* Divider */
  .divider { border: none; border-top: 1px solid var(--rule); margin: 20px 0; }

  /* Table */
  .table-wrap { max-height: 440px; overflow-y: auto; }
  .table-wrap::-webkit-scrollbar { width: 4px; }
  .table-wrap::-webkit-scrollbar-thumb { background: var(--rule-dark); }
  table { width: 100%; border-collapse: collapse; font-size: 11px; }
  th {
    text-align: left; padding: 7px 12px;
    font-size: 9px; letter-spacing: 0.15em; text-transform: uppercase;
    color: var(--muted); border-bottom: 2px solid var(--rule);
    background: var(--paper2); position: sticky; top: 0;
  }
  td { padding: 10px 12px; border-bottom: 1px solid var(--rule); vertical-align: top; }
  tr:last-child td { border-bottom: none; }
  tr:hover td { background: #faf8f3; }

  /* Badges */
  .badge {
    display: inline-block; padding: 2px 8px;
    font-size: 9px; letter-spacing: 0.08em; text-transform: uppercase; border: 1px solid;
  }
  .b-pending { color: var(--muted); border-color: var(--rule); background: var(--paper2); }
  .b-running { color: var(--blue); border-color: #a8c4e0; background: var(--blue-bg); animation: pulse 1.2s ease-in-out infinite; }
  .b-done    { color: var(--green); border-color: #a0d4b8; background: var(--green-bg); }
  .b-flagged { color: var(--amber); border-color: #e0c080; background: var(--amber-bg); }
  .b-error   { color: var(--red); border-color: #e0a0a0; background: var(--red-bg); }
  @keyframes pulse { 0%,100%{opacity:1} 50%{opacity:.5} }

  /* Result detail */
  .detail { font-size: 10px; color: var(--muted); margin-top: 5px; line-height: 1.7; }
  .detail a { color: var(--green); text-decoration: none; }
  .detail a:hover { text-decoration: underline; }
  .detail.warn { color: var(--amber); }
  .detail.err  { color: var(--red); }

  /* Stats */
  .stats { display: grid; grid-template-columns: repeat(4, 1fr); gap: 1px; background: var(--rule); border: 1px solid var(--rule); margin-bottom: 20px; }
  .stat { background: var(--paper); padding: 16px 18px; }
  .stat-n { font-family: 'Libre Baskerville', serif; font-size: 36px; font-weight: 700; line-height: 1; color: var(--ink); }
  .stat-n.g { color: var(--green); }
  .stat-n.a { color: var(--amber); }
  .stat-n.r { color: var(--red); }
  .stat-l { font-size: 9px; letter-spacing: 0.15em; text-transform: uppercase; color: var(--muted); margin-top: 5px; }

  /* Progress */
  .progress-track { height: 3px; background: var(--rule); margin-bottom: 20px; }
  .progress-fill { height: 100%; background: var(--green); transition: width 0.4s ease; box-shadow: 0 0 6px #2d6a4f55; }

  /* Log */
  .log {
    background: #111210; color: #888; font-size: 11px; line-height: 1.9;
    padding: 14px 16px; height: 220px; overflow-y: auto; margin-bottom: 20px;
    border: 1px solid #222;
  }
  .log::-webkit-scrollbar { width: 4px; }
  .log::-webkit-scrollbar-thumb { background: #333; }
  .log-row { display: flex; gap: 14px; }
  .log-t { color: #3a3a38; flex-shrink: 0; }
  .log-s { color: #5aaa78; }
  .log-w { color: #c49a30; }
  .log-e { color: #b05050; }
  .log-i { color: #5080b0; }

  /* Buttons */
  .btn {
    display: inline-flex; align-items: center; gap: 8px;
    padding: 11px 22px; border: 1px solid var(--ink); background: var(--ink);
    color: var(--paper); font-size: 11px; letter-spacing: 0.12em; text-transform: uppercase;
    cursor: pointer; transition: opacity 0.15s; white-space: nowrap;
  }
  .btn:hover:not(:disabled) { opacity: 0.75; }
  .btn:disabled { opacity: 0.3; cursor: not-allowed; }
  .btn-ghost { background: transparent; color: var(--ink); border-color: var(--rule-dark); }
  .btn-ghost:hover:not(:disabled) { background: var(--paper2); opacity: 1; }
  .actions { display: flex; gap: 10px; flex-wrap: wrap; align-items: center; }

  /* Inline code */
  code { background: var(--paper2); border: 1px solid var(--rule); padding: 1px 5px; font-size: 10px; }
`

// ─── App ──────────────────────────────────────────────────────────────────────

export default function App() {
  const [suppliers, setSuppliers] = useState([])
  const [results,   setResults]   = useState({})
  const [statuses,  setStatuses]  = useState({})
  const [logs,      setLogs]      = useState([])
  const [running,   setRunning]   = useState(false)
  const [finished,  setFinished]  = useState(false)
  const [dragOver,  setDragOver]  = useState(false)
  const logEl = useRef(null)
  const abort = useRef(false)

  const hasKey = import.meta.env.VITE_ANTHROPIC_API_KEY &&
    import.meta.env.VITE_ANTHROPIC_API_KEY !== 'your_api_key_here'

  const log = useCallback((msg, type = '') => {
    setLogs(prev => [...prev, { t: ts(), msg, type }])
    requestAnimationFrame(() => {
      if (logEl.current) logEl.current.scrollTop = logEl.current.scrollHeight
    })
  }, [])

  const onFile = async (file) => {
    if (!file) return
    try {
      const list = await parseExcel(file)
      setSuppliers(list)
      setResults({})
      setStatuses({})
      setLogs([])
      setFinished(false)
      log('Loaded ' + list.length + ' suppliers from ' + file.name, 's')
    } catch (err) {
      log('File error: ' + err.message, 'e')
    }
  }

  const runAgent = async () => {
    if (!suppliers.length || running) return
    setRunning(true)
    setFinished(false)
    abort.current = false
    log('─── Agent starting ───', 'i')

    for (let i = 0; i < suppliers.length; i++) {
      if (abort.current) { log('Stopped by user.', 'w'); break }
      const s = suppliers[i]
      setStatuses(p => ({ ...p, [s.id]: 'running' }))
      log('[' + (i + 1) + '/' + suppliers.length + '] ' + s.name, 'i')

      try {
        const r = await researchSupplier(s.name)
        setResults(p => ({ ...p, [s.id]: r }))

        if (!r.companyFound || r.matchConfidence === 'low') {
          setStatuses(p => ({ ...p, [s.id]: 'flagged' }))
          log('  ⚑ Uncertain match — flagged for manual review', 'w')
        } else if (r.dataOutdated) {
          setStatuses(p => ({ ...p, [s.id]: 'flagged' }))
          log('  ⚑ Data from ' + r.reportingYear + ' is outdated — flagged', 'w')
        } else {
          setStatuses(p => ({ ...p, [s.id]: 'done' }))
          log('  ✓ Complete', 's')
        }
      } catch (err) {
        setStatuses(p => ({ ...p, [s.id]: 'error' }))
        setResults(p => ({ ...p, [s.id]: { error: err.message } }))
        log('  ✗ ' + err.message, 'e')
      }
    }

    setRunning(false)
    setFinished(true)
    log('─── Agent complete ───', 's')
  }

  const completed = Object.values(statuses).filter(s => s !== 'pending' && s !== 'running').length
  const flagged   = Object.values(statuses).filter(s => s === 'flagged').length
  const errors    = Object.values(statuses).filter(s => s === 'error').length
  const pct       = suppliers.length ? Math.round(completed / suppliers.length * 100) : 0

  return (
    <>
      <style>{css}</style>
      <div className="app">

        <div className="masthead">
          <div className="masthead-label">Annual Sustainability Reporting · Supplier Intelligence Tool</div>
          <h1>Emissions &amp; <em>Human Rights</em><br />Supplier Agent</h1>
          <p>
            Upload your supplier list. The agent researches publicly reported ESG data —
            Scope 1/2/3 emissions, methodology, assurance status, and human rights policies —
            then exports a structured spreadsheet for your annual sustainability report.
          </p>
        </div>

        {!hasKey && (
          <div className="api-banner">
            <span>⚠</span>
            <span>
              API key not configured. Copy <code>.env.example</code> to <code>.env</code> and add your
              Anthropic API key from{' '}
              <a href="https://console.anthropic.com/settings/keys" target="_blank" rel="noreferrer" style={{ color: 'var(--amber)' }}>
                console.anthropic.com
              </a>
              , then restart the dev server.
            </span>
          </div>
        )}

        <div className="body">

          {/* ── Step 1: Upload ── */}
          <div className="section">
            <div className="section-head">
              <span className="section-num">01</span>
              <span className="section-title">Upload Supplier List</span>
            </div>
            <div className="section-body">
              <div
                className={'upload-zone' + (dragOver ? ' over' : '')}
                onDragOver={e => { e.preventDefault(); setDragOver(true) }}
                onDragLeave={() => setDragOver(false)}
                onDrop={e => { e.preventDefault(); setDragOver(false); onFile(e.dataTransfer.files[0]) }}
              >
                <input
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  onChange={e => { if (e.target.files[0]) onFile(e.target.files[0]) }}
                />
                <div className="upload-icon">↑</div>
                <div className="upload-hint">
                  <strong>Drop your Excel file here</strong> or click to browse<br />
                  Expected columns: <strong>Supplier Name</strong> · <strong>Internal Supplier ID</strong> · <strong>Spend</strong>
                </div>
              </div>

              {suppliers.length > 0 && (
                <>
                  <div className="divider" />
                  <div className="table-wrap">
                    <table>
                      <thead>
                        <tr>
                          <th>Supplier Name</th>
                          <th>Internal ID</th>
                          <th>Spend</th>
                          <th>Status</th>
                        </tr>
                      </thead>
                      <tbody>
                        {suppliers.map(s => {
                          const st = statuses[s.id] || 'pending'
                          const r  = results[s.id]
                          return (
                            <tr key={s.id}>
                              <td>
                                <div>{s.name}</div>
                                {r && !r.error && (st === 'done' || st === 'flagged') && (
                                  <div className={'detail' + (st === 'flagged' ? ' warn' : '')}>
                                    {st === 'done' && (
                                      <>
                                        S1: {r.scope1 || '—'} · S2: {r.scope2 || '—'} · S3: {r.scope3 || '—'}<br />
                                        HR Policy: {r.humanRightsPolicy} · Year: {r.reportingYear || '?'}<br />
                                        {r.emissionsSourceUrl && (
                                          <a href={r.emissionsSourceUrl} target="_blank" rel="noreferrer">↗ View source</a>
                                        )}
                                      </>
                                    )}
                                    {st === 'flagged' && (
                                      r.matchNote || (r.dataOutdated
                                        ? 'Data from ' + r.reportingYear + ' — older than 2 years'
                                        : 'Low confidence match — verify manually')
                                    )}
                                  </div>
                                )}
                                {r && r.error && (
                                  <div className="detail err">{r.error}</div>
                                )}
                              </td>
                              <td style={{ color: 'var(--muted)' }}>{s.supplierId}</td>
                              <td style={{ color: 'var(--muted)' }}>{s.spend}</td>
                              <td>
                                {st === 'pending' && <span className="badge b-pending">Pending</span>}
                                {st === 'running' && <span className="badge b-running">● Searching</span>}
                                {st === 'done'    && <span className="badge b-done">✓ Done</span>}
                                {st === 'flagged' && <span className="badge b-flagged">⚑ Flagged</span>}
                                {st === 'error'   && <span className="badge b-error">✗ Error</span>}
                              </td>
                            </tr>
                          )
                        })}
                      </tbody>
                    </table>
                  </div>
                </>
              )}
            </div>
          </div>

          {/* ── Step 2: Run ── */}
          {suppliers.length > 0 && (
            <div className="section">
              <div className="section-head">
                <span className="section-num">02</span>
                <span className="section-title">Run Agent</span>
              </div>
              <div className="section-body">

                {(running || finished) && (
                  <>
                    <div className="stats">
                      <div className="stat">
                        <div className="stat-n">{suppliers.length}</div>
                        <div className="stat-l">Total Suppliers</div>
                      </div>
                      <div className="stat">
                        <div className={'stat-n' + (completed > 0 ? ' g' : '')}>{completed}</div>
                        <div className="stat-l">Processed</div>
                      </div>
                      <div className="stat">
                        <div className={'stat-n' + (flagged > 0 ? ' a' : '')}>{flagged}</div>
                        <div className="stat-l">Flagged</div>
                      </div>
                      <div className="stat">
                        <div className={'stat-n' + (errors > 0 ? ' r' : '')}>{errors}</div>
                        <div className="stat-l">Errors</div>
                      </div>
                    </div>

                    <div className="progress-track">
                      <div className="progress-fill" style={{ width: pct + '%' }} />
                    </div>
                  </>
                )}

                <div ref={logEl} className="log">
                  {logs.length === 0
                    ? <div style={{ color: '#333' }}>Agent log will appear here once you start...</div>
                    : logs.map((l, i) => (
                        <div key={i} className="log-row">
                          <span className="log-t">{l.t}</span>
                          <span className={'log-' + (l.type || 'x')}>{l.msg}</span>
                        </div>
                      ))
                  }
                </div>

                <div className="actions">
                  {!running && !finished && (
                    <button className="btn" onClick={runAgent} disabled={!hasKey}>
                      ▶ Run Agent
                    </button>
                  )}
                  {running && (
                    <button className="btn btn-ghost" onClick={() => { abort.current = true }}>
                      ■ Stop
                    </button>
                  )}
                  {(running || finished) && completed > 0 && (
                    <button className="btn" onClick={() => exportToExcel(suppliers, results)}>
                      ↓ Export Spreadsheet
                    </button>
                  )}
                  {finished && (
                    <button className="btn btn-ghost" onClick={() => {
                      setStatuses({})
                      setResults({})
                      setLogs([])
                      setFinished(false)
                    }}>
                      ↺ Re-run
                    </button>
                  )}
                  {!hasKey && (
                    <span style={{ fontSize: '11px', color: 'var(--amber)' }}>
                      ⚠ Add API key to .env to enable
                    </span>
                  )}
                </div>

              </div>
            </div>
          )}

        </div>
      </div>
    </>
  )
}
