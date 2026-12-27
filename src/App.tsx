import { useEffect, useMemo, useRef, useState } from 'react'
import { BookOpen, Camera, FileDown, FilePlus2, Search, Trash2, Upload, Cloud, Smartphone } from 'lucide-react'
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } from 'docx'

type Source = { id: string; text: string; note: string; status: 'pending' | 'checked' }
type Project = { id: string; title: string; updatedAt: string; sources: Source[] }
const STORAGE_KEY = 'daf-mekorot-projects-v1'
const makeId = () => crypto.randomUUID()

function App() {
  const [projects, setProjects] = useState<Project[]>(() => {
    try { return JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]') as Project[] } catch { return [] }
  })
  const [activeId, setActiveId] = useState<string | null>(projects[0]?.id ?? null)
  const [search, setSearch] = useState('')
  const [notice, setNotice] = useState('')
  const imageInput = useRef<HTMLInputElement>(null)
  const active = projects.find(p => p.id === activeId) ?? null
  const visibleProjects = useMemo(() => projects.filter(p => p.title.toLowerCase().includes(search.toLowerCase())), [projects, search])

  useEffect(() => { localStorage.setItem(STORAGE_KEY, JSON.stringify(projects)) }, [projects])
  const updateActive = (fn: (p: Project) => Project) => setProjects(prev => prev.map(p => p.id === activeId ? fn(p) : p))
  const createProject = () => {
    const p: Project = { id: makeId(), title: 'דף מקורות חדש', updatedAt: new Date().toISOString(), sources: [] }
    setProjects(prev => [p, ...prev]); setActiveId(p.id)
  }
  const addSources = (raw: string) => {
    const lines = raw.split(/\r?\n/).map(s => s.trim()).filter(Boolean)
    if (!lines.length || !activeId) return
    updateActive(p => ({ ...p, updatedAt: new Date().toISOString(), sources: [...p.sources, ...lines.map(text => ({ id: makeId(), text, note: '', status: 'pending' as const }))] }))
  }
  const updateSource = (id: string, patch: Partial<Source>) => updateActive(p => ({ ...p, updatedAt: new Date().toISOString(), sources: p.sources.map(s => s.id === id ? { ...s, ...patch } : s) }))
  const removeSource = (id: string) => updateActive(p => ({ ...p, sources: p.sources.filter(s => s.id !== id) }))
  const exportDocx = async () => {
    if (!active) return
    const children = [
      new Paragraph({ text: active.title, heading: HeadingLevel.TITLE, alignment: AlignmentType.RIGHT, bidirectional: true }),
      ...active.sources.flatMap((s, i) => [
        new Paragraph({ children: [new TextRun({ text: `${i + 1}. ${s.text}`, bold: true, color: '1F3864' })], alignment: AlignmentType.RIGHT, bidirectional: true }),
        ...(s.note ? [new Paragraph({ children: [new TextRun({ text: s.note, italics: true })], alignment: AlignmentType.RIGHT, bidirectional: true })] : [])
      ])
    ]
    const blob = await Packer.toBlob(new Document({ sections: [{ properties: {}, children }] }))
    const url = URL.createObjectURL(blob); const a = document.createElement('a')
    a.href = url; a.download = `${active.title.replace(/[\\/:*?"<>|]/g, '-')}.docx`; a.click()
    URL.revokeObjectURL(url); setNotice('מסמך Word הורד למכשיר')
  }
  const importText = async (file?: File) => {
    if (!file || !activeId) return
    const text = await file.text()
    addSources(text)
    setNotice('הטקסט יובא. כדאי לעבור על הפענוח ולתקן לפני הפקה.')
  }
  const handleImage = (file?: File) => {
    if (!file) return
    setNotice('התמונה התקבלה. זיהוי כתב יד בעברית יחובר בשלב הבא; כרגע יש להקליד או להדביק את המקורות ידנית.')
  }
  return <div className="app-shell">
    <header className="topbar">
      <div className="brand"><div className="brand-mark"><BookOpen size={22}/></div><div><strong>דפי מקורות</strong><small>בית מלאכה למקורות תורניים</small></div></div>
      <div className="top-actions"><span className="sync"><Cloud size={15}/> שמירה במכשיר</span><span className="device"><Smartphone size={16}/> מותאם לנייד</span></div>
    </header>
    <main className="layout">
      <aside className="sidebar">
        <button className="primary new-project" onClick={createProject}><FilePlus2 size={18}/> דף מקורות חדש</button>
        <div className="searchbox"><Search size={16}/><input value={search} onChange={e => setSearch(e.target.value)} placeholder="חיפוש דפים"/></div>
        <div className="side-label">הדפים שלי <span>{projects.length}</span></div>
        {visibleProjects.map(p => <button key={p.id} className={`project-link ${activeId === p.id ? 'selected' : ''}`} onClick={() => setActiveId(p.id)}><BookOpen size={16}/><span>{p.title}</span></button>)}
        {!projects.length && <p className="empty-side">הדפים שתיצור יופיעו כאן.</p>}
        <div className="sidebar-foot">גרסת התחלה · 0.1.0</div>
      </aside>
      <section className="workspace">
        {active ? <>
          <div className="page-heading"><div><div className="eyebrow">סביבת עבודה</div><input className="title-input" value={active.title} onChange={e => updateActive(p => ({...p, title:e.target.value}))}/><p>הוסף מראי מקומות, סדר אותם והפק מסמך Word.</p></div><button className="primary export" onClick={exportDocx} disabled={!active.sources.length}><FileDown size={17}/> הפק Word</button></div>
          <div className="input-panel">
            <div className="panel-heading"><div><strong>הוספת מקורות</strong><span>כל שורה תהפוך לפריט נפרד ברשימה</span></div></div>
            <SourceEntry onAdd={addSources}/>
            <div className="upload-row">
              <button className="secondary" onClick={() => imageInput.current?.click()}><Camera size={17}/> צילום / העלאת פתק</button>
              <button className="secondary" onClick={() => document.getElementById('text-file')?.click()}><Upload size={17}/> ייבוא קובץ טקסט</button>
              <input ref={imageInput} hidden type="file" accept="image/*" capture="environment" onChange={e => handleImage(e.target.files?.[0])}/>
              <input id="text-file" hidden type="file" accept=".txt,.md,.csv" onChange={e => importText(e.target.files?.[0])}/>
            </div>
          </div>
          <div className="sources-header"><div><h2>רשימת המקורות</h2><span>{active.sources.length} פריטים</span></div>{active.sources.length > 0 && <button className="text-button" onClick={() => updateActive(p => ({...p, sources:[]}))}><Trash2 size={15}/> ניקוי הרשימה</button>}</div>
          {!active.sources.length ? <div className="empty-state"><div className="empty-icon"><BookOpen size={28}/></div><strong>עדיין אין מקורות בדף הזה</strong><p>הדבק רשימת מראי מקומות או הוסף אותם אחד־אחד.</p></div> :
            <div className="source-list">{active.sources.map((s,i) => <article className="source-card" key={s.id}><div className="source-number">{i+1}</div><div className="source-content"><input className="source-text" value={s.text} onChange={e => updateSource(s.id,{text:e.target.value})} aria-label="מראה מקום"/><input className="note-input" value={s.note} onChange={e => updateSource(s.id,{note:e.target.value})} placeholder="הערה / גבול הציטוט (לא חובה)"/><div className="source-meta"><span className={s.status === 'checked' ? 'checked' : ''}>{s.status === 'checked' ? 'נבדק ידנית' : 'ממתין לאימות מקור'}</span><button onClick={() => updateSource(s.id,{status:s.status === 'checked' ? 'pending' : 'checked'})}>{s.status === 'checked' ? 'בטל סימון' : 'סמן כנבדק'}</button></div></div><button className="icon-button" title="הסר מקור" onClick={() => removeSource(s.id)}><Trash2 size={16}/></button></article>)}</div>}
          {notice && <div className="notice" role="status">{notice}<button onClick={() => setNotice('')}>×</button></div>}
        </> : <div className="welcome"><div className="welcome-icon"><BookOpen size={32}/></div><h1>דפי מקורות</h1><p>מרכז אחד לאיסוף, ארגון והפקת מקורות תורניים — במחשב ובטלפון.</p><button className="primary" onClick={createProject}><FilePlus2 size={18}/> יצירת דף ראשון</button></div>}
      </section>
    </main>
  </div>
}

function SourceEntry({ onAdd }: { onAdd: (value: string) => void }) {
  const [value, setValue] = useState('')
  return <><textarea value={value} onChange={e => setValue(e.target.value)} placeholder={'לדוגמה:\nברכות דף ב ע״א\nרמב״ם הלכות תפילה פרק א הלכה א\nשו״ע אורח חיים סימן פט סעיף א'} rows={4}/><div className="entry-footer"><span>אפשר להדביק כמה שורות בבת אחת</span><button className="primary" disabled={!value.trim()} onClick={() => {onAdd(value);setValue('')}}>הוסף לרשימה</button></div></>
}
export default App