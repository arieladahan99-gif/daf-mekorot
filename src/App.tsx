import { useEffect, useMemo, useRef, useState } from 'react'
import { BookOpen, Camera, FileDown, FilePlus2, Search, Trash2, Upload, Cloud, Smartphone, Library, ScanText, Link2, CheckCircle2, RefreshCw, Download } from 'lucide-react'
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell, WidthType, BorderStyle, PageOrientation } from 'docx'
import { createWorker } from 'tesseract.js'

type Source = { id:string; text:string; note:string; status:'pending'|'checked'; quote:string; url:string; provider:string }
type Project = { id:string; title:string; updatedAt:string; sources:Source[]; notes:string }
type SearchHit = { title:string; snippet:string; url:string; provider:string }
const KEY='daf-mekorot-projects-v2'
const uid=()=>crypto.randomUUID()
const blankSource=(text:string):Source=>({id:uid(),text,note:'',status:'pending',quote:'',url:'',provider:''})
const borderNone={style:BorderStyle.NONE,size:0,color:'FFFFFF'}
const noBorders={top:borderNone,bottom:borderNone,left:borderNone,right:borderNone,insideHorizontal:borderNone,insideVertical:borderNone}

function App(){
 const [projects,setProjects]=useState<Project[]>(()=>{try{return JSON.parse(localStorage.getItem(KEY)||'[]')}catch{return []}})
 const [activeId,setActiveId]=useState<string|null>(projects[0]?.id??null)
 const [filter,setFilter]=useState(''); const [entry,setEntry]=useState(''); const [notice,setNotice]=useState('')
 const [busy,setBusy]=useState(false); const [searchHits,setSearchHits]=useState<SearchHit[]>([])
 const [searchTerm,setSearchTerm]=useState(''); const [ocrText,setOcrText]=useState(''); const [ocrProgress,setOcrProgress]=useState(0)
 const [tab,setTab]=useState<'sources'|'search'>('sources')
 const photoRef=useRef<HTMLInputElement>(null); const fileRef=useRef<HTMLInputElement>(null)
 const active=projects.find(p=>p.id===activeId)||null
 const visible=useMemo(()=>projects.filter(p=>p.title.includes(filter)),[projects,filter])
 useEffect(()=>{localStorage.setItem(KEY,JSON.stringify(projects))},[projects])
 const update=(fn:(p:Project)=>Project)=>setProjects(old=>old.map(p=>p.id===activeId?fn(p):p))
 const create=()=>{const p:Project={id:uid(),title:'דף מקורות חדש',updatedAt:new Date().toISOString(),sources:[],notes:''};setProjects(x=>[p,...x]);setActiveId(p.id)}
 const add=(value:string)=>{if(!activeId)return;const lines=value.split(/\r?\n/).map(x=>x.trim()).filter(Boolean);if(!lines.length)return;update(p=>({...p,updatedAt:new Date().toISOString(),sources:[...p.sources,...lines.map(blankSource)]}));setNotice(`נוספו ${lines.length} מקורות לרשימה`)}
 const patch=(id:string,v:Partial<Source>)=>update(p=>({...p,updatedAt:new Date().toISOString(),sources:p.sources.map(s=>s.id===id?{...s,...v}:s)}))
 const remove=(id:string)=>update(p=>({...p,sources:p.sources.filter(s=>s.id!==id)}))
 const move=(id:string,dir:number)=>update(p=>{const i=p.sources.findIndex(s=>s.id===id),j=i+dir;if(j<0||j>=p.sources.length)return p;const a=[...p.sources];[a[i],a[j]]=[a[j],a[i]];return {...p,sources:a}})
 const importFile=async(file?:File)=>{if(!file)return;try{const t=await file.text();add(t);setNotice('הקובץ יובא. בדוק את פיצול השורות לפני הפקה.')}catch{setNotice('לא ניתן לקרוא את הקובץ הזה. כרגע נתמכים קובצי TXT/MD/CSV.')} }
 const runOcr=async(file?:File)=>{if(!file)return;setBusy(true);setOcrText('');setOcrProgress(0);try{const worker=await createWorker('heb+eng',1,{logger:m=>{if(m.status==='recognizing text')setOcrProgress(Math.round(m.progress*100))}});const result=await worker.recognize(file);setOcrText(result.data.text.trim());await worker.terminate();setNotice('הזיהוי הסתיים. חובה לבדוק ולתקן את הטקסט לפני הוספתו.')}catch(e){setNotice('זיהוי כתב היד נכשל. אפשר לנסות צילום חד יותר או להקליד ידנית.')}finally{setBusy(false)}}
 const findSources=async()=>{if(!searchTerm.trim())return;setBusy(true);setSearchHits([]);try{
  const q=encodeURIComponent(searchTerm.trim())
  const [wiki,sefaria]=await Promise.allSettled([
   fetch(`https://he.wikisource.org/w/api.php?action=query&list=search&srsearch=${q}&srlimit=8&format=json&origin=*`).then(r=>r.json()),
   fetch(`https://www.sefaria.org/api/search-wrapper?q=${q}&type=exact&field=naive_lemmatizer&size=8`).then(r=>r.json())
  ])
  const hits:SearchHit[]=[]
  if(wiki.status==='fulfilled')for(const x of wiki.value?.query?.search||[])hits.push({title:x.title,snippet:String(x.snippet||'').replace(/<[^>]+>/g,''),url:`https://he.wikisource.org/wiki/${encodeURIComponent(x.title.replace(/ /g,'_'))}`,provider:'ויקיטקסט'})
  if(sefaria.status==='fulfilled'){const arr=sefaria.value?.hits?.hits||sefaria.value?.hits||[];for(const x of arr.slice(0,8)){const s=x._source||x;const ref=s.ref||s.title||s.heTitle||'תוצאה מספריא';hits.push({title:String(ref),snippet:String(s.content||s.he||s.exact||'נמצאה התאמה במאגר ספריא'),url:`https://www.sefaria.org/${encodeURIComponent(String(ref).replace(/ /g,'_'))}?lang=he`,provider:'ספריא'})}}
  setSearchHits(hits);if(!hits.length)setNotice('לא התקבלו תוצאות. נסה ניסוח קצר יותר או בדוק את המראה מקום ידנית.')
 }catch{setNotice('החיפוש לא הצליח. בדוק חיבור לאינטרנט ונסה שוב.')}finally{setBusy(false)}}
 const fetchFullSourceText=async(h:SearchHit):Promise<string>=>{
  if(h.provider==='ויקיטקסט'){
   const path=new URL(h.url).pathname;
   const title=decodeURIComponent(path.split('/wiki/')[1]||'').replace(/_/g,' ');
   const api='https://he.wikisource.org/w/api.php?action=query&prop=extracts&explaintext=1&exsectionformat=plain&exchars=20000&titles='+encodeURIComponent(title)+'&format=json&origin=*';
   const data=await fetch(api).then(r=>{if(!r.ok)throw new Error('wiki request failed');return r.json()});
   const page=Object.values(data?.query?.pages||{})[0] as any;
   const text=String(page?.extract||'').trim();
   if(!text)throw new Error('No full text returned');
   return text;
  }
  if(h.provider==='ספריא'){
   const path=new URL(h.url).pathname.replace(/^\\/+|\\/+$/g,'');
   const ref=decodeURIComponent(path.split('/')[0]||'').replace(/_/g,' ');
   const data=await fetch('https://www.sefaria.org/api/texts/'+encodeURIComponent(ref)+'?context=0').then(r=>{if(!r.ok)throw new Error('sefaria request failed');return r.json()});
   const flatten=(v:any):string=>Array.isArray(v)?v.map(flatten).filter(Boolean).join('\\n'):typeof v==='string'?v: v&&typeof v==='object'?Object.values(v).map(flatten).filter(Boolean).join('\\n'):'';
   const text=flatten(data?.he).trim();
   if(!text)throw new Error('No Hebrew text returned');
   return text;
  }
  throw new Error('Unsupported source provider');
 };
 const addHit=async(h:SearchHit)=>{
  if(!activeId)return;
  setBusy(true);
  try{
   const fullText=await fetchFullSourceText(h);
   update(p=>({...p,sources:[...p.sources,{...blankSource(h.title),url:h.url,provider:h.provider,quote:fullText}],updatedAt:new Date().toISOString()}));
   setNotice('נוסח המקור המלא נשלף והוסף למסמך. יש לבדוק התאמה למראה המקום ולחתוך לגבול הציטוט המבוקש.');
  }catch{
   setNotice('לא הצלחתי לשלוף את נוסח המקור המלא. לא הוכנס snippet במקום ציטוט. פתח את המקור בקישור והעתק את הנוסח ידנית.');
  }finally{setBusy(false)}
 }
 const exportDocx=async()=>{if(!active)return;setBusy(true);try{
  const children:any[]=[new Paragraph({text:active.title,heading:HeadingLevel.TITLE,alignment:AlignmentType.RIGHT,bidirectional:true})]
  if(active.notes)children.push(new Paragraph({children:[new TextRun({text:active.notes,italics:true})],alignment:AlignmentType.RIGHT,bidirectional:true,spacing:{after:240}}))
  active.sources.forEach((s,i)=>{
   children.push(new Paragraph({children:[new TextRun({text:`${i+1}. ${s.text}`,bold:true,color:'1F3864',size:24})],alignment:AlignmentType.RIGHT,bidirectional:true,spacing:{before:180,after:80}}))
   if(s.quote)children.push(new Paragraph({text:s.quote,alignment:AlignmentType.RIGHT,bidirectional:true,spacing:{after:80}}))
   if(s.note)children.push(new Paragraph({children:[new TextRun({text:s.note,italics:true})],alignment:AlignmentType.RIGHT,bidirectional:true,spacing:{after:80}}))
   if(s.url)children.push(new Paragraph({children:[new TextRun({text:`קישור למקור: ${s.url}`,color:'4472C4',underline:{}})],alignment:AlignmentType.RIGHT,bidirectional:true,spacing:{after:100}}))
   const box=new Table({width:{size:100,type:WidthType.PERCENTAGE},columnWidths:[7000,3000],borders:noBorders,rows:[new TableRow({children:[
    new TableCell({width:{size:7000,type:WidthType.DXA},children:[new Paragraph({text:'',bidirectional:true})],borders:noBorders}),
    new TableCell({width:{size:3000,type:WidthType.DXA},children:[new Paragraph({children:[new TextRun({text:'תמצות:',bold:true,color:'1F3864',size:18})],alignment:AlignmentType.RIGHT,bidirectional:true}),new Paragraph({text:' ',alignment:AlignmentType.RIGHT,bidirectional:true})],borders:noBorders})
   ]})]});children.push(box)
  })
  children.push(new Paragraph({text:'טבלת מקורות וקישורים',heading:HeadingLevel.HEADING_1,pageBreakBefore:true,alignment:AlignmentType.RIGHT,bidirectional:true}))
  const rows=[new TableRow({tableHeader:true,children:['מס׳','ציון המקור','מאגר','קישור'].map(t=>new TableCell({children:[new Paragraph({children:[new TextRun({text:t,bold:true})],alignment:AlignmentType.RIGHT,bidirectional:true})]}))})]
  active.sources.forEach((s,i)=>rows.push(new TableRow({children:[String(i+1),s.text,s.provider||'לא אומת',s.url||'לא נמצא קישור'].map(t=>new TableCell({children:[new Paragraph({text:t,alignment:AlignmentType.RIGHT,bidirectional:true})]}))})))
  children.push(new Table({rows,width:{size:100,type:WidthType.PERCENTAGE},columnWidths:[700,3500,1400,4400]}))
  const doc=new Document({sections:[{properties:{page:{margin:{top:1134,bottom:1020,left:567,right:1985,gutter:0},size:{orientation:PageOrientation.PORTRAIT}}},children}]})
  const blob=await Packer.toBlob(doc);const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=`${active.title.replace(/[\\/:*?"<>|]/g,'-')}.docx`;a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);setNotice('מסמך Word נוצר והורד. זהו עיצוב בסיסי; קוביות התמצות מוצגות בטבלה ולא כטבלאות צפות בשוליים.')
 }catch(e){setNotice('יצירת קובץ Word נכשלה.')}finally{setBusy(false)}}
 const exportBackup=()=>{const blob=new Blob([JSON.stringify(projects,null,2)],{type:'application/json'});const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download='daf-mekorot-backup.json';a.click();URL.revokeObjectURL(url)}
 return <div className="shell" dir="rtl">
  <header className="top"><div className="brand"><div className="logo"><BookOpen/></div><div><b>דפי מקורות</b><small>איסוף · בירור · עריכה · הפקה</small></div></div><div className="topright"><span><Cloud size={15}/> שמירה מקומית פעילה</span><button className="ghost" onClick={exportBackup} title="גיבוי כל הדפים"><Download size={17}/></button></div></header>
  <div className="body"><aside className="side"><button className="primary full" onClick={create}><FilePlus2 size={17}/> דף חדש</button><label className="filter"><Search size={16}/><input value={filter} onChange={e=>setFilter(e.target.value)} placeholder="חיפוש בדפים"/></label><div className="sidetitle">הדפים שלי <span>{projects.length}</span></div>{visible.map(p=><button key={p.id} className={`proj ${activeId===p.id?'active':''}`} onClick={()=>setActiveId(p.id)}><BookOpen size={16}/><span>{p.title}</span></button>)}{!projects.length&&<p className="muted">עדיין לא יצרת דפים.</p>}<div className="sidebottom">גרסה 0.2 · שמירה במכשיר זה</div></aside>
  <main className="main">{active?<><div className="heading"><div><div className="kicker">סביבת עבודה</div><input className="title" value={active.title} onChange={e=>update(p=>({...p,title:e.target.value}))}/><p>הכנס מראי מקומות, בדוק מקורות והפק מסמך Word.</p></div><button className="primary export" disabled={!active.sources.length||busy} onClick={exportDocx}><FileDown size={17}/> הפק Word</button></div>
   <div className="tabs"><button className={tab==='sources'?'chosen':''} onClick={()=>setTab('sources')}><BookOpen size={16}/> רשימת מקורות</button><button className={tab==='search'?'chosen':''} onClick={()=>setTab('search')}><Library size={16}/> חיפוש במאגרים</button></div>
   {tab==='sources'?<><section className="panel"><h3>הוספת מקורות</h3><p className="hint">אפשר להדביק רשימה שלמה — כל שורה תהפוך למקור נפרד.</p><textarea className="entry" rows={4} value={entry} onChange={e=>setEntry(e.target.value)} placeholder={'ברכות דף ב ע״א\nרמב״ם הלכות תפילה פרק א הלכה א\nשו״ע אורח חיים סימן פט סעיף א'}/><div className="actions"><span className="hint">מקורות שעדיין לא אומתו יסומנו בהתאם.</span><button className="primary" disabled={!entry.trim()} onClick={()=>{add(entry);setEntry('')}}>הוסף לרשימה</button></div><div className="upload"><button className="secondary" onClick={()=>photoRef.current?.click()}><Camera size={16}/> צילום פתק בכתב יד</button><button className="secondary" onClick={()=>fileRef.current?.click()}><Upload size={16}/> ייבוא TXT</button><input ref={photoRef} hidden type="file" accept="image/*" capture="environment" onChange={e=>runOcr(e.target.files?.[0])}/><input ref={fileRef} hidden type="file" accept=".txt,.md,.csv" onChange={e=>importFile(e.target.files?.[0])}/></div>
   {busy&&ocrProgress>0&&<div className="progress"><div style={{width:ocrProgress+'%'}}/></div>}{ocrText&&<div className="ocr"><div><ScanText size={16}/> טקסט שזוהה — יש לבדוק ולתקן</div><textarea rows={6} value={ocrText} onChange={e=>setOcrText(e.target.value)}/><button className="primary" onClick={()=>{add(ocrText);setOcrText('')}}>הוסף טקסט לרשימה</button></div>}</section>
   <div className="listhead"><div><h2>רשימת המקורות</h2><span>{active.sources.length} פריטים</span></div>{active.sources.length>0&&<button className="dangerlink" onClick={()=>update(p=>({...p,sources:[]}))}><Trash2 size={15}/> נקה הכול</button>}</div>
   {!active.sources.length?<div className="empty"><BookOpen size={30}/><b>עדיין אין מקורות בדף הזה</b><p>הדבק רשימה או הוסף מקורות אחד־אחד.</p></div>:<div className="cards">{active.sources.map((s,i)=><article className="source" key={s.id}><div className="num">{i+1}</div><div className="sourcebody"><input className="source-title" value={s.text} onChange={e=>patch(s.id,{text:e.target.value})}/><textarea className="quote" rows={s.quote?3:1} value={s.quote} onChange={e=>patch(s.id,{quote:e.target.value})} placeholder="ציטוט מדויק (הדבק לאחר אימות במקור)"/><input className="note" value={s.note} onChange={e=>patch(s.id,{note:e.target.value})} placeholder="הערת הרב / גבול הציטוט / תמצות"/><div className="meta"><span className={s.status==='checked'?'ok':''}>{s.status==='checked'?<><CheckCircle2 size={13}/> נבדק ידנית</>:'ממתין לאימות'}</span>{s.provider&&<span>{s.provider}</span>}{s.url&&<a href={s.url} target="_blank" rel="noreferrer"><Link2 size={13}/> פתח מקור</a>}<button onClick={()=>patch(s.id,{status:s.status==='checked'?'pending':'checked'})}>{s.status==='checked'?'בטל בדיקה':'סמן כנבדק'}</button><button onClick={()=>move(s.id,-1)}>↑</button><button onClick={()=>move(s.id,1)}>↓</button></div></div><button className="delete" onClick={()=>remove(s.id)} title="מחיקת מקור"><Trash2 size={16}/></button></article>)}</div>}</>:<section className="panel"><h3>חיפוש במאגרים</h3><p className="hint">חיפוש מקביל בוויקיטקסט ובספריא. תוצאות החיפוש הן נקודות פתיחה בלבד, לא ציטוט מאומת.</p><div className="searchrow"><input value={searchTerm} onChange={e=>setSearchTerm(e.target.value)} onKeyDown={e=>e.key==='Enter'&&findSources()} placeholder="לדוגמה: קידושין דף ב עמוד א"/><button className="primary" onClick={findSources} disabled={busy||!searchTerm.trim()}><Search size={16}/> חפש</button></div>{busy&&<p className="hint"><RefreshCw className="spin" size={14}/> מחפש במאגרים…</p>}{searchHits.map((h,i)=><article className="hit" key={i}><div><b>{h.title}</b><small>{h.provider}</small><p>{h.snippet}</p></div><div className="hitactions"><a href={h.url} target="_blank" rel="noreferrer">פתח מקור</a><button className="secondary" onClick={()=>addHit(h)}>הוסף לדף</button></div></article>)}</section>}
   <section className="panel bottomnotes"><h3>הערות כלליות לדף</h3><textarea rows={2} value={active.notes} onChange={e=>update(p=>({...p,notes:e.target.value}))} placeholder="הנחיות, הערות הרב, סימנים קשורים…"/></section>
   {notice&&<div className="notice" role="status">{notice}<button onClick={()=>setNotice('')}>×</button></div>}
  </>:<div className="welcome"><div className="welcomeicon"><BookOpen size={34}/></div><h1>דפי מקורות</h1><p>סביבת עבודה לאיסוף, בירור, עריכה והפקת מקורות תורניים.</p><button className="primary" onClick={create}><FilePlus2 size={18}/> יצירת דף ראשון</button></div>}</main></div>
  <footer className="foot"><span><Smartphone size={14}/> מותאם למחשב ולטלפון</span><span>המידע נשמר בדפדפן במכשיר זה. מומלץ להוריד גיבוי מדי פעם.</span></footer>
 </div>
}
export default App