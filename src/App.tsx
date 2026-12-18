import { useMemo, useState } from 'react'
import * as XLSX from 'xlsx'
import {
  Activity, BarChart3, Bell, ChevronDown, CheckCircle2, Clock3, Download,
  FileCheck2, FileSpreadsheet, Files, FolderOpen, History, LayoutDashboard,
  Play, Search, Settings, UploadCloud, Users, XCircle, Zap
} from 'lucide-react'
import './App.css'

type Page = 'Dashboard' | 'Reference Documents' | 'Submission Sheet' | 'Reference Analysis' |
  'Bulk Evaluation' | 'Evaluation Results' | 'Final Report' | 'History' | 'Analytics' | 'Settings'

type Submission = {
  serial: number
  projectId: string
  projectName: string
  submissionName: string
  link: string
  status: 'Pending' | 'Processing' | 'Completed' | 'Failed' | 'Manual Review'
  score: number
}

const navItems: { label: Page; icon: typeof LayoutDashboard }[] = [
  { label: 'Dashboard', icon: LayoutDashboard },
  { label: 'Reference Documents', icon: FolderOpen },
  { label: 'Submission Sheet', icon: FileSpreadsheet },
  { label: 'Reference Analysis', icon: Files },
  { label: 'Bulk Evaluation', icon: Zap },
  { label: 'Evaluation Results', icon: FileCheck2 },
  { label: 'Final Report', icon: Download },
  { label: 'History', icon: History },
  { label: 'Analytics', icon: BarChart3 },
  { label: 'Settings', icon: Settings },
]

const referenceFields = [
  'Assignment',
  'Submission Guidelines',
  'Sample Submission',
  'Submission Evaluation',
]

const initialSubmissions: Submission[] = []

function App() {
  const [page, setPage] = useState<Page>('Dashboard')
  const [references, setReferences] = useState<Record<string, File | null>>({})
  const [submissions, setSubmissions] = useState<Submission[]>(initialSubmissions)
  const [running, setRunning] = useState(false)
  const [progress, setProgress] = useState(0)
  const [search, setSearch] = useState('')
  const [frameworkApproved, setFrameworkApproved] = useState(false)
  const [sheetName, setSheetName] = useState('No sheet uploaded')

  const stats = useMemo(() => ({
    total: submissions.length,
    completed: submissions.filter((item) => item.status === 'Completed').length,
    processing: submissions.filter((item) => item.status === 'Processing').length,
    failed: submissions.filter((item) => item.status === 'Failed').length,
  }), [submissions])

  const referenceCount = Object.values(references).filter(Boolean).length
  const referencesComplete = referenceCount === 4

  function handleReference(index: number, file?: File) {
    if (!file) return
    setReferences((current) => ({ ...current, [referenceFields[index]]: file }))
  }

  async function handleSheet(file?: File) {
    if (!file) return
    setSheetName(file.name)
    const buffer = await file.arrayBuffer()
    const workbook = XLSX.read(buffer)
    const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(workbook.Sheets[workbook.SheetNames[0]], { defval: '' })
    const parsed = rows.map((row, index) => {
      const get = (names: string[]) => names.map((name) => row[name]).find((value) => String(value ?? '').trim()) ?? ''
      return {
        serial: index + 1,
        projectId: String(get(['Project ID', 'project id', 'ProjectId']) || `PRJ-${2400 + index + 1}`),
        projectName: String(get(['Project Name', 'project name']) || 'Untitled Project'),
        submissionName: String(get(['Submission Name', 'Submission', 'SubmissionName']) || 'Submission'),
        link: String(get(['Submitted Link', 'Submission Link', 'Link', 'Drive Link']) || ''),
        status: 'Pending' as Submission['status'],
        score: 0,
      }
    }).filter((row) => row.link)
    if (parsed.length) setSubmissions(parsed)
  }

  function startEvaluation() {
    if (referenceCount < 4) {
      setPage('Reference Documents')
      return
    }
    if (!frameworkApproved) {
      setPage('Reference Analysis')
      return
    }
    if (submissions.length === 0) {
      setPage('Submission Sheet')
      return
    }
    setRunning(false)
    setProgress(0)
  }

  function downloadReport() {
    const worksheet = XLSX.utils.json_to_sheet(submissions.map((item) => ({
      'Serial Number': item.serial,
      'Project ID': item.projectId,
      'Project Name': item.projectName,
      'Submission Name': item.submissionName,
      'Submitted Link': item.link,
      'Evaluation Status': item.status,
      'Total Marks': item.score,
      'Maximum Marks': 100,
      'Percentage': `${item.score}%`,
    })))
    const workbook = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Consolidated Evaluation Results')
    XLSX.writeFile(workbook, 'Evalora-Consolidated-Evaluation.xlsx')
  }

  const filtered = submissions.filter((item) =>
    `${item.projectId} ${item.projectName} ${item.submissionName}`.toLowerCase().includes(search.toLowerCase())
  )

  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-mark"><span>E</span></div>
          <div><strong>Evalora</strong><small>AI Evaluation</small></div>
        </div>
        <nav>
          {navItems.map(({ label, icon: Icon }) => (
            <button
              key={label}
              className={page === label ? 'nav-item active' : 'nav-item'}
              disabled={
                (label === 'Reference Analysis' && !referencesComplete) ||
                (label === 'Submission Sheet' && !referencesComplete) ||
                ((label === 'Bulk Evaluation' || label === 'Evaluation Results' || label === 'Final Report') &&
                  (!referencesComplete || !frameworkApproved))
              }
              onClick={() => setPage(label)}
            >
              <Icon size={18} /><span>{label}</span>
            </button>
          ))}
        </nav>
        <div className="admin-card">
          <div className="admin-avatar">AK</div>
          <div><strong>Admin</strong><small>Evaluator account</small></div>
          <ChevronDown size={16} />
        </div>
      </aside>

      <main className="main">
        <header className="topbar">
          <div><p className="eyebrow">EVALUATION CONSOLE</p><h1>{page}</h1></div>
          <div className="top-actions">
            <label className="search"><Search size={17} /><input value={search} onChange={(event) => setSearch(event.target.value)} placeholder="Search projects" /></label>
            <button className="icon-button" aria-label="Notifications"><Bell size={18} /><i /></button>
          </div>
        </header>

        {page === 'Dashboard' && (
          <div className="content">
            <section className="welcome">
              <div><span className="status-chip"><span /> System ready</span><h2>Good morning, Admin</h2><p>Monitor evaluation runs and prepare your next report.</p></div>
              <button className="primary" onClick={() => setPage('Reference Documents')}><UploadCloud size={18} /> New evaluation</button>
            </section>
            <section className="stats-grid">
              <Metric label="Total submissions" value={submissions.length.toString()} icon={Users} tone="blue" />
              <Metric label="Reference documents" value={referenceCount.toString()} icon={Files} tone="violet" />
              <Metric label="Completed" value={stats.completed.toString()} icon={CheckCircle2} tone="green" />
              <Metric label="Need attention" value={(stats.failed + submissions.filter((item) => item.status === 'Manual Review').length).toString()} icon={Activity} tone="orange" />
            </section>
            <section className="dashboard-grid">
              <div className="panel run-panel">
                <div className="panel-head"><div><p>ACTIVE RUN</p><h3>Bulk evaluation progress</h3></div><span className={running ? 'live-pill' : 'idle-pill'}>{running ? 'In progress' : 'Paused'}</span></div>
                <div className="progress-ring" style={{ '--progress': `${progress * 3.6}deg` } as React.CSSProperties}><div><strong>{progress}%</strong><span>complete</span></div></div>
                <div className="run-details"><span><b>{stats.completed}</b> Completed</span><span><b>{stats.processing}</b> Processing</span><span><b>{submissions.length - stats.completed - stats.processing}</b> Pending</span></div>
              </div>
              <div className="panel activity-panel">
                <div className="panel-head"><div><p>RECENT ACTIVITY</p><h3>Evaluation jobs</h3></div><button onClick={() => setPage('Evaluation Results')}>View all</button></div>
                {submissions.slice(0, 5).map((item) => <div className="activity-row" key={item.serial}><StatusIcon status={item.status} /><div><strong>{item.projectName}</strong><span>{item.submissionName}</span></div><em className={`status-text ${item.status.toLowerCase().replace(' ', '-')}`}>{item.status}</em></div>)}
              </div>
            </section>
          </div>
        )}

        {page === 'Reference Documents' && (
          <div className="content">
            <section className="section-heading"><div><p>UPLOAD CENTER</p><h2>Reference Documents</h2></div><span>{referenceCount}/4 uploaded</span></section>
            <div className="upload-grid">
              {referenceFields.map((field, index) => (
                <label className={references[field] ? 'upload-card uploaded' : 'upload-card'} key={field}>
                  <input type="file" accept=".pdf,.doc,.docx,.ppt,.pptx,.xls,.xlsx" onChange={(event) => handleReference(index, event.target.files?.[0])} />
                  {references[field] ? <FileCheck2 size={28} /> : <UploadCloud size={28} />}<strong>{field}</strong>
                  <span>{references[field]?.name || 'PDF, DOCX, PPTX or XLSX · Max 25 MB'}</span><em>{references[field] ? 'Replace file' : 'Choose file'}</em>
                </label>
              ))}
            </div>
            <div className="bottom-action"><button className="secondary" onClick={() => setReferences({})}>Clear all</button><button className="primary" disabled={referenceCount < 4} onClick={() => setPage('Submission Sheet')}>Continue to submission sheet</button></div>
          </div>
        )}

        {page === 'Submission Sheet' && (
          <div className="content">
            <section className="section-heading"><div><p>BULK INPUT</p><h2>Submission Sheet Upload</h2></div></section>
            <div className="workflow-status">
              <div className="workflow-step complete"><CheckCircle2 size={16} /><span>1. Reference documents uploaded</span></div>
              <div className="workflow-step current"><FileSpreadsheet size={16} /><span>2. Upload student Drive links</span></div>
            </div>
            <div className="sheet-layout">
              <label className="sheet-drop">
                <input type="file" accept=".xlsx,.xls,.csv" onChange={(event) => handleSheet(event.target.files?.[0])} />
                <div className="drop-icon"><UploadCloud size={30} /></div><h3>Upload student submission sheet</h3><p>Browse XLSX, XLS or CSV files</p><button type="button" className="primary">Browse files</button>
              </label>
              <div className="panel sheet-info"><h3>Required columns</h3>{['Project ID', 'Project Name', 'Submission Name', 'Submitted Link'].map((field) => <div className="column-row" key={field}><CheckCircle2 size={16} /><span>{field}</span></div>)}<div className="sheet-meta"><span>Current file</span><strong>{sheetName}</strong></div></div>
            </div>
          </div>
        )}

        {page === 'Reference Analysis' && (
          <div className="content">
            <section className="section-heading"><div><p>AI FRAMEWORK</p><h2>Reference Analysis</h2></div><span className="ready-badge">Ready for review</span></section>
            <div className="analysis-grid">
              <div className="panel framework-panel"><h3>Evaluation framework summary</h3>{[
                ['Assignment objectives', 'Identify the problem, methods, deliverables and required implementation evidence.'],
                ['Evaluation questions', 'All questions and checkpoints from the uploaded question document.'],
                ['Scoring rules', 'Apply the uploaded rubric weights without exceeding each maximum mark.'],
                ['Evidence policy', 'Scores require supporting evidence from the actual student submission.'],
              ].map(([title, text]) => <div className="framework-row" key={title}><CheckCircle2 size={18} /><div><strong>{title}</strong><p>{text}</p></div></div>)}</div>
              <div className="panel approval-panel"><div className="approval-icon"><FileCheck2 size={28} /></div><h3>Framework approval required</h3><p>Evaluation will remain paused until you approve the extracted framework.</p><label className="checkbox"><input type="checkbox" checked={frameworkApproved} onChange={(event) => setFrameworkApproved(event.target.checked)} /><span>I have reviewed the framework</span></label><button className="primary full" disabled={!frameworkApproved} onClick={() => setPage('Bulk Evaluation')}>Approve & continue to evaluation</button></div>
            </div>
          </div>
        )}

        {(page === 'Bulk Evaluation' || page === 'Evaluation Results') && (
          <div className="content">
            <section className="section-heading"><div><p>{page === 'Bulk Evaluation' ? 'PROCESSING' : 'REPORTING'}</p><h2>{page}</h2></div>{page === 'Bulk Evaluation' && <button className="primary" disabled={running || submissions.length === 0} onClick={startEvaluation}><Play size={17} /> Start bulk evaluation</button>}</section>
            {page === 'Bulk Evaluation' && running && <div className="panel live-progress"><div><strong>Evaluating submissions</strong><span>{progress}%</span></div><div className="linear-progress"><i style={{ width: `${progress}%` }} /></div></div>}
            <ResultsTable submissions={filtered} search={search} />
          </div>
        )}

        {page === 'Final Report' && (
          <div className="content"><section className="section-heading"><div><p>DELIVERABLES</p><h2>Final Report Sheet</h2></div></section><div className="report-grid"><div className="panel report-preview"><div className="excel-icon"><FileSpreadsheet size={32} /></div><h3>Consolidated Evaluation Results</h3><p>{submissions.length} submissions · 9 report columns</p><button className="primary" onClick={downloadReport}><Download size={17} /> Download Excel</button></div><div className="panel report-preview muted-preview"><div className="excel-icon"><Files size={32} /></div><h3>PDF Report Bundle</h3><p>Individual reports and summary ZIP</p><button className="secondary" disabled>Generate bundle</button></div></div></div>
        )}
        {page === 'History' && <HistoryPage />}
        {page === 'Analytics' && <AnalyticsPage submissions={submissions} />}
        {page === 'Settings' && <SettingsPage />}
      </main>
    </div>
  )
}

function Metric({ label, value, icon: Icon, tone }: { label: string; value: string; icon: typeof Users; tone: string }) {
  return <div className="metric"><div className={`metric-icon ${tone}`}><Icon size={20} /></div><div><span>{label}</span><strong>{value}</strong></div></div>
}

function StatusIcon({ status }: { status: Submission['status'] }) {
  if (status === 'Completed') return <div className="row-icon completed"><CheckCircle2 size={17} /></div>
  if (status === 'Failed') return <div className="row-icon failed"><XCircle size={17} /></div>
  if (status === 'Processing') return <div className="row-icon processing"><Clock3 size={17} /></div>
  return <div className="row-icon review"><Activity size={17} /></div>
}

function ResultsTable({ submissions, search }: { submissions: Submission[]; search: string }) {
  return <div className="panel table-panel"><div className="table-head"><div><h3>Submission results</h3><p>{submissions.length} records</p></div>{search && <span>Filtered results</span>}</div><div className="table-wrap"><table><thead><tr><th>#</th><th>Project</th><th>Submission</th><th>Submitted link</th><th>Status</th><th>Score</th></tr></thead><tbody>{submissions.map((item) => <tr key={item.serial}><td>{String(item.serial).padStart(2, '0')}</td><td><strong>{item.projectName}</strong><span>{item.projectId}</span></td><td>{item.submissionName}</td><td><a href={item.link.startsWith('http') ? item.link : `https://${item.link}`} target="_blank" rel="noreferrer">Open source</a></td><td><em className={`table-status ${item.status.toLowerCase().replace(' ', '-')}`}>{item.status}</em></td><td><b>{item.status === 'Completed' ? `${item.score}%` : '—'}</b></td></tr>)}</tbody></table></div></div>
}

function HistoryPage() {
  return <div className="content"><section className="section-heading"><div><p>ARCHIVE</p><h2>Evaluation History</h2></div></section><div className="panel empty-state"><History size={28} /><h3>No evaluation history</h3><p>Completed evaluation runs will appear here.</p></div></div>
}

function AnalyticsPage({ submissions }: { submissions: Submission[] }) {
  const completed = submissions.filter((item) => item.status === 'Completed')
  const average = completed.length ? Math.round(completed.reduce((sum, item) => sum + item.score, 0) / completed.length) : 0
  return <div className="content"><section className="section-heading"><div><p>PERFORMANCE</p><h2>Analytics</h2></div></section><div className="analytics-grid"><div className="panel"><span>Average score</span><strong>{average}%</strong></div><div className="panel"><span>Completed</span><strong>{completed.length}</strong></div><div className="panel"><span>Submission total</span><strong>{submissions.length}</strong></div></div></div>
}

function SettingsPage() {
  return <div className="content"><section className="section-heading"><div><p>CONFIGURATION</p><h2>Settings</h2></div></section><div className="settings-grid"><div className="panel"><h3>Evaluation settings</h3><label>AI provider<select><option>Gemini</option><option>Azure OpenAI</option></select></label><label>Worker concurrency<input type="number" defaultValue={8} /></label><label>Processing retries<input type="number" defaultValue={3} /></label></div><div className="panel"><h3>Data management</h3><label className="checkbox"><input type="checkbox" defaultChecked /><span>Retain evaluation history</span></label><label className="checkbox"><input type="checkbox" defaultChecked /><span>Generate individual PDF reports</span></label><button className="primary">Save settings</button></div></div></div>
}

export default App
