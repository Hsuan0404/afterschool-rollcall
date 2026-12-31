// Run initialize once from the spreadsheet-bound Apps Script editor.
const TABLES = {
  classes:{name:'課後班', columns:['id','name'], headers:['id','name'], numbers:['id']},
  students:{name:'學生名冊', columns:['id','grade','number','name','active','class_id'], headers:['編號','年級','座號','姓名','啟用狀態','課後班編號'], numbers:['id','active','class_id']},
  teachers:{name:'課後班老師', columns:['id','name','active'], headers:['編號','老師姓名','啟用狀態'], numbers:['id','active']},
  sessions:{name:'點名場次', columns:['id','day','slot','saved_at','teacher_name','class_id','teacher_id'], headers:['編號','日期','時段','儲存時間','點名老師','課後班編號','老師編號'], numbers:['id','class_id','teacher_id']},
  marks:{name:'點名明細', columns:['day','slot','student_name','status','note','session_id','student_id'], headers:['日期','點名時段','學生姓名','狀態','備註','場次編號','學生編號'], numbers:['session_id','student_id']}
};
const GRADE_NAMES=['','一年級','二年級','三年級','四年級','五年級','六年級'];
const STATUS_NAMES={present:'出席',leave:'請假',absent:'缺席'};
const MONTH_HEADERS=['月份','課後班','年級','座號','姓名','第一次出席次數','第二次出席次數'];

function initialize() {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('請從 Google 試算表的 Apps Script 編輯器執行初始化。');
  // Existing version 2 sheets must be migrated before initialization.
  Object.keys(TABLES).forEach(key=>{
    const t=TABLES[key], sheet=ss.getSheetByName(t.name) || ss.insertSheet(t.name);
    if (sheet.getLastRow()===0) {
      sheet.getRange(1,1,1,t.headers.length).setValues([t.headers]);
      sheet.setFrozenRows(1);
      sheet.getRange(1,1,1,t.headers.length).setFontWeight('bold');
    } else {
      const header=sheet.getRange(1,1,1,t.headers.length).getDisplayValues()[0];
      if (header.join('|')!==t.headers.join('|')) throw new Error('請先執行 migrateTeacherDisplay：'+t.name);
    }
    formatTable_(sheet,t);
    const hidden={students:[6,1],sessions:[6,2],marks:[6,2]}[key];
    if (hidden) sheet.hideColumns(hidden[0],hidden[1]);
  });
  ss.setSpreadsheetTimeZone('Asia/Taipei');
  PropertiesService.getScriptProperties().setProperty('ATTENDANCE_SHEET_ID',ss.getId());
  if (ss.getSheetByName(TABLES.classes.name).getLastRow()===1)
    ss.getSheetByName(TABLES.classes.name).getRange(2,1,1,2).setValues([[1,'課後照顧班']]);
  writeGuide_(ss);
  updateMonthly_(ss);
}

function formatTable_(sheet,t) {
  t.columns.forEach((col,i)=>{
    if (['grade','number','day','slot','name','status','note','teacher_name','student_name'].includes(col))
      sheet.getRange(1,i+1,sheet.getMaxRows(),1).setNumberFormat('@');
    if (col==='saved_at') sheet.getRange(2,i+1,sheet.getMaxRows()-1,1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
  });
}
function writeGuide_(ss) {
  const sheet=ss.getSheetByName('欄位說明') || ss.insertSheet('欄位說明');
  sheet.clearContents();
  const rows=[
    ['工作表／欄位','意義'],
    ['學生名冊／編號','系統產生的學生識別編號，與座號不同。'],
    ['學生名冊／年級','一年級至六年級，決定每週點名排程。'],
    ['學生名冊／座號、姓名','學生原年級內的座號與姓名。'],
    ['學生名冊／啟用狀態','1 表示在目前名冊內，會列入點名；0 表示已移出名冊，保留歷史紀錄。'],
    ['點名場次／編號','每一日期、課後班與時段的場次識別編號。'],
    ['點名場次／日期、時段','點名日期及 12:50 或 16:10；舊紀錄可能為 15:50。'],
    ['點名場次／儲存時間','最後儲存時間，臺灣時間 24 小時制。'],
    ['點名場次／點名老師','該次儲存點名時選取的老師。舊紀錄可能空白。'],
    ['課後班老師','維護可供選擇的老師。啟用狀態 1 表示可選，0 表示停用。'],
    ['點名明細／日期、點名時段、學生姓名','直接顯示點名日期、時段與學生姓名。'],
    ['隱藏的識別欄位','課後班編號、老師編號、場次編號及學生編號供系統維持對應，請勿刪除。'],
    ['點名明細／狀態','出席表示有上課；請假表示已請假；缺席為舊版缺席紀錄。'],
    ['點名明細／備註','老師填寫的補充說明，可留空。'],
    ['每月出席統計','每月依學生分開計算兩個時段的出席場次，請假與缺席不計。']
  ];
  sheet.getRange(1,1,rows.length,2).setValues(rows);
  sheet.setFrozenRows(1);
  sheet.getRange(1,1,1,2).setFontWeight('bold');
}

function slotLabel_(slot) {
  return slot==='12:50'?'第一次（12:50）':['16:10','15:50'].includes(slot)?'第二次（'+slot+'）':slot;
}

// Run once on the version 2 spreadsheet before deploying this version.
function migrateTeacherDisplay() {
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const ss=SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) throw new Error('請從試算表執行遷移。');
    const header=name=>ss.getSheetByName(name)?.getRange(1,1,1,1).getDisplayValues()[0][0];
    if (header('點名明細')==='日期') { initialize(); return; }
    const read=(name,expected)=>{
      const sh=ss.getSheetByName(name);
      if (!sh || sh.getRange(1,1,1,expected.length).getDisplayValues()[0].join('|')!==expected.join('|'))
        throw new Error('欄位不符，尚未修改資料：'+name);
      const n=sh.getLastRow();
      return n<2?[]:sh.getRange(2,1,n-1,expected.length).getValues().filter(r=>r[0]!=='')
        .map(r=>Object.fromEntries(expected.map((c,i)=>[c,r[i]])));
    };
    const students=read('學生名冊',['編號','年級','座號','姓名','啟用狀態']);
    const sessions=read('點名場次',['編號','日期','時段','儲存時間']);
    const marks=read('點名明細',['場次編號','學生編號','狀態','備註']);
    const links=read('課後班對照',['類型','編號','課後班編號']);
    const classId=(kind,id)=>Number(links.find(l=>l['類型']===kind && Number(l['編號'])===Number(id))?.['課後班編號']||0);
    const dayValue=v=>v instanceof Date?Utilities.formatDate(v,'Asia/Taipei','yyyy-MM-dd'):String(v);
    const studentRows=students.map(r=>({id:Number(r['編號']),grade:r['年級'],number:String(r['座號']),name:String(r['姓名']),active:Number(r['啟用狀態']),class_id:classId('學生',r['編號'])}));
    const sessionRows=sessions.map(r=>({id:Number(r['編號']),day:dayValue(r['日期']),slot:String(r['時段']),saved_at:r['儲存時間'],teacher_name:'',teacher_id:0,class_id:classId('場次',r['編號'])}));
    const markRows=marks.map(r=>{
      const s=sessionRows.find(x=>x.id===Number(r['場次編號'])), t=studentRows.find(x=>x.id===Number(r['學生編號']));
      if (!s || !t) throw new Error('明細有無法對應的場次或學生，尚未修改資料。');
      return {session_id:s.id,student_id:t.id,day:s.day,slot:slotLabel_(s.slot),student_name:t.name,status:r['狀態'],note:r['備註']};
    });
    if ([...studentRows,...sessionRows].some(r=>!r.class_id)) throw new Error('有資料缺少課後班對應，尚未修改資料。');
    const stamp=Utilities.formatDate(new Date(),'Asia/Taipei','yyyyMMdd_HHmmss');
    ['學生名冊','點名場次','點名明細'].forEach(name=>ss.getSheetByName(name).copyTo(ss).setName('備份_'+name+'_'+stamp));
    ss.setSpreadsheetTimeZone('Asia/Taipei');
    const data={students:studentRows,sessions:sessionRows,marks:markRows,teachers:[]};
    Object.keys(data).forEach(key=>{
      const t=TABLES[key], sh=ss.getSheetByName(t.name)||ss.insertSheet(t.name);
      sh.clearContents(); sh.getRange(1,1,1,t.headers.length).setValues([t.headers]);
      formatTable_(sh,t);
      if (data[key].length) writeRows_(ss,key,data[key]);
    });
    initialize(); SpreadsheetApp.flush();
    console.log('遷移完成。學生 '+studentRows.length+' 人，場次 '+sessionRows.length+' 筆，明細 '+markRows.length+' 筆。');
  } finally { lock.releaseLock(); }
}

// Rebuild the generated monthly sheet from attendance marks.
function refreshMonthlySummary() {
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try { updateMonthly_(spreadsheet_()); } finally { lock.releaseLock(); }
}
function updateMonthly_(ss) {
  const store=readStore_(ss), months=[...new Set(store.sessions.map(s=>s.day.slice(0,7)).filter(m=>/^\d{4}-\d{2}$/.test(m)))].sort();
  const counts=new Map();
  const sessions=new Map(store.sessions.map(s=>[s.id,s]));
  store.marks.forEach(m=>{
    if (m.status!=='present') return;
    const s=sessions.get(m.session_id);
    if (!s) return;
    const slot=s.slot==='12:50'?0:['16:10','15:50'].includes(s.slot)?1:-1;
    if (slot<0) return;
    const key=s.day.slice(0,7)+'|'+m.student_id, n=counts.get(key)||[0,0];
    n[slot]++; counts.set(key,n);
  });
  const rows=[];
  months.forEach(month=>store.students.slice().sort((a,b)=>a.class_id-b.class_id || a.grade-b.grade || String(a.number).localeCompare(String(b.number),'zh-TW',{numeric:true})).forEach(s=>{
    const n=counts.get(month+'|'+s.id)||[0,0];
    const hadRecord=store.marks.some(m=>m.student_id===s.id && sessions.get(m.session_id)?.day.startsWith(month));
    if (!s.active && !hadRecord) return;
    rows.push([month,store.classes.find(c=>c.id===s.class_id)?.name || '',GRADE_NAMES[s.grade]||'',String(s.number),s.name,n[0],n[1]]);
  }));
  const sheet=ss.getSheetByName('每月出席統計') || ss.insertSheet('每月出席統計');
  if (sheet.getLastRow()>0 && sheet.getRange(1,1,1,MONTH_HEADERS.length).getDisplayValues()[0].join('|')!==MONTH_HEADERS.join('|'))
    throw new Error('每月出席統計欄位不符，請先確認工作表。');
  sheet.clearContents();
  sheet.getRange(1,1,1,MONTH_HEADERS.length).setValues([MONTH_HEADERS]).setFontWeight('bold');
  sheet.setFrozenRows(1);
  if (rows.length) {
    if (rows.length+1>sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(),rows.length+1-sheet.getMaxRows());
    sheet.getRange(2,1,rows.length,4).setNumberFormat('@');
    sheet.getRange(2,1,rows.length,MONTH_HEADERS.length).setValues(rows);
  }
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('課後班點名系統')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}

function spreadsheet_() {
  const id=PropertiesService.getScriptProperties().getProperty('ATTENDANCE_SHEET_ID');
  if (!id) throw new Error('請先在試算表的 Apps Script 編輯器執行 initialize。');
  return SpreadsheetApp.openById(id);
}
function readStore_(ss,keys) {
  const store={classes:[],students:[],teachers:[],sessions:[],marks:[]};
  Object.keys(TABLES).forEach(key=>{
    if (keys && !keys.includes(key)) return;
    store[key]=readTable_(ss,key);
  });
  return store;
}
function readTable_(ss,key) {
  const t=TABLES[key], sheet=ss.getSheetByName(t.name);
  if (!sheet) throw new Error('找不到工作表：'+t.name);
  const n=sheet.getLastRow();
  return n<2?[]:sheet.getRange(2,1,n-1,t.columns.length).getValues().map((row,i)=>{
    const obj={_row:i+2};
    t.columns.forEach((col,j)=>{
      const v=row[j];
      if (col==='grade') obj[col]=GRADE_NAMES.indexOf(String(v))>0?GRADE_NAMES.indexOf(String(v)):Number(v)||0;
      else if (col==='status') obj[col]=Object.keys(STATUS_NAMES).find(k=>STATUS_NAMES[k]===v) || String(v??'');
      else if (col==='saved_at') obj[col]=v instanceof Date?v.toISOString():String(v??'');
      else obj[col]=t.numbers.includes(col)?Number(v||0):String(v??'');
    });
    return obj;
  }).filter(row=>row[t.numbers[0]]>0);
}
function writeRows_(ss,key,rows) {
  if (!rows.length) return;
  const t=TABLES[key], sheet=ss.getSheetByName(t.name);
  const values=r=>t.columns.map(c=>{
    if (c==='grade') return GRADE_NAMES[Number(r[c])] || (GRADE_NAMES.includes(r[c]) ? r[c] : '');
    if (c==='status') return STATUS_NAMES[r[c]] || r[c] || '';
    if (c==='saved_at') return new Date(r[c]);
    return r[c]??'';
  });
  const updates=rows.filter(r=>r._row).sort((a,b)=>a._row-b._row);
  // Write adjacent rows together to reduce spreadsheet calls.
  for (let i=0;i<updates.length;) {
    let end=i+1;
    while (end<updates.length && updates[end]._row===updates[end-1]._row+1) end++;
    sheet.getRange(updates[i]._row,1,end-i,t.columns.length).setValues(updates.slice(i,end).map(values));
    i=end;
  }
  const additions=rows.filter(r=>!r._row);
  if (additions.length) {
    const start=sheet.getLastRow()+1, needed=start+additions.length-1;
    if (needed>sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(),needed-sheet.getMaxRows());
    sheet.getRange(start,1,additions.length,t.columns.length).setValues(additions.map(values));
  }
}
function nextId_(rows) { return rows.reduce((n,r)=>Math.max(n,r.id),0)+1; }
function grades_(day,slot) {
  const d=new Date(day+'T12:00:00Z');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day||'') || !Number.isFinite(d.getTime()) || d.toISOString().slice(0,10)!==day) return [];
  const w=d.getUTCDay();
  if (w<1 || w>5) return [];
  if (slot==='16:10') return [1,2,3,4,5,6];
  if (slot!=='12:50') return [];
  return [1,2,3,4,5,6].filter(g=>g<=2?[1,3,4,5].includes(w):g<=4?[3,5].includes(w):w===3);
}
function roster_(store,id) {
  return store.students.filter(s=>s.class_id===id && s.active===1).sort((a,b)=>
    (a.grade||99)-(b.grade||99) || String(a.number).localeCompare(String(b.number),'zh-TW',{numeric:true}) || a.id-b.id);
}
function fields_(s) {
  const grade=Number(s.grade), number=String(s.number||'').trim(), name=String(s.name||'').trim();
  if (!Number.isInteger(grade) || grade<1 || grade>6 || !number || number.length>12 || !name || name.length>60)
    throw new Error('請填寫有效的年級、座號與姓名。');
  return {grade,number,name};
}
function sameSeat_(a,b) {
  const x=String(a.number), y=String(b.number);
  return a.grade===b.grade && (/^\d+$/.test(x) && /^\d+$/.test(y)?Number(x)===Number(y):x===y);
}
function sessionData_(store,id,day,slot) {
  const all=roster_(store,id), grades=grades_(day,slot), students=all.filter(s=>grades.includes(s.grade));
  const matches=s=>s.class_id===id && s.day===day;
  const session=store.sessions.find(s=>matches(s) && s.slot===slot) ||
    (slot==='16:10' ? store.sessions.find(s=>matches(s) && s.slot==='15:50') : null);
  const ids=new Set(students.map(s=>s.id));
  const marks=session?store.marks.filter(m=>m.session_id===session.id && ids.has(m.student_id)):[];
  return {session:session||null,students,marks,grades,unassigned:all.filter(s=>!s.grade).length};
}
function query_(path) {
  const parts=String(path).split('?'), q={};
  (parts[1]||'').split('&').filter(Boolean).forEach(pair=>{
    const p=pair.split('=');
    q[decodeURIComponent(p[0].replace(/\+/g,' '))]=decodeURIComponent((p.slice(1).join('=')||'').replace(/\+/g,' '));
  });
  return {path:parts[0],q};
}
function clean_(value) {
  return JSON.parse(JSON.stringify(value,(k,v)=>k==='_row'?undefined:v));
}

// One entry point used by the HTML service page.
function attendanceApi(path,body) {
  const lock=body===undefined || body===null?null:LockService.getScriptLock();
  if (lock) lock.waitLock(15000);
  try {
    const ss=spreadsheet_(), parsed=query_(path), q=parsed.q;
    const keys=['/api/classes','/api/roster','/api/student'].includes(parsed.path) ? ['classes','students'] : null;
    const store=readStore_(ss,keys);
    const id=Number(q.classId||0), p=parsed.path, b=body;
    let result;
    if (b===undefined || b===null) {
      if (p==='/api/classes') result=store.classes.map(c=>({...c,count:roster_(store,c.id).length}));
      else if (p==='/api/teachers') result=store.teachers.filter(t=>t.active===1);
      else if (p==='/api/roster') result=roster_(store,id);
      else if (p==='/api/attendance') result=sessionData_(store,id,q.day,q.slot);
      else if (p==='/api/report') {
        result=[];
        store.sessions.filter(s=>s.day>=q.from && s.day<=q.to && (!id || s.class_id===id)).forEach(s=>{
          const group=store.classes.find(c=>c.id===s.class_id);
          store.marks.filter(m=>m.session_id===s.id).forEach(m=>{
            const student=store.students.find(t=>t.id===m.student_id);
            if (group && student) result.push({day:s.day,slot:s.slot,class_name:group.name,grade:student.grade,
              number:student.number,name:student.name,status:m.status,note:m.note});
          });
        });
        result.sort((a,b)=>b.day.localeCompare(a.day)||a.slot.localeCompare(b.slot)||a.class_name.localeCompare(b.class_name)||
          a.grade-b.grade||a.number.localeCompare(b.number,'zh-TW',{numeric:true}));
      } else throw new Error('找不到查詢。');
    } else if (p==='/api/teachers') {
      const name=String(b.name||'').trim();
      if (!name || name.length>60 || store.teachers.some(t=>t.name===name && t.active===1))
        throw new Error('請填寫未使用的老師姓名。');
      const teacher={id:nextId_(store.teachers),name,active:1};
      writeRows_(ss,'teachers',[teacher]); result=teacher;
    } else if (p==='/api/classes') {
      const name=String(b.name||'').trim();
      if (!name || name.length>60 || store.classes.some(c=>c.name===name)) throw new Error('請填寫未使用的課後班名稱。');
      const entry={id:nextId_(store.classes),name};
      writeRows_(ss,'classes',[entry]); result={id:entry.id};
    } else if (p==='/api/roster') {
      const classId=Number(b.classId);
      if (!store.classes.some(c=>c.id===classId) || !Array.isArray(b.students) || !b.students.length) throw new Error('請填寫學生資料。');
      const existing=roster_(store,classId), entries=b.students.map(fields_);
      let next=nextId_(store.students);
      entries.forEach(s=>{
        if (existing.some(t=>sameSeat_(t,s))) throw new Error('同年級座號不可重複。');
        existing.push(s); Object.assign(s,{id:next++,class_id:classId,active:1});
      });
      writeRows_(ss,'students',entries); result={added:entries.length};
    } else if (p==='/api/student') {
      const student=store.students.find(s=>s.id===Number(b.id) && s.active===1);
      if (!student) throw new Error('找不到學生。');
      if (b.archive) student.active=0;
      else {
        const entry=fields_(b);
        if (roster_(store,student.class_id).some(s=>s.id!==student.id && sameSeat_(s,entry))) throw new Error('同年級座號不可重複。');
        Object.assign(student,entry);
      }
      writeRows_(ss,'students',[student]); result={ok:true};
    } else if (p==='/api/attendance') {
      const classId=Number(b.classId), view=sessionData_(store,classId,b.day,b.slot);
      const teacher=store.teachers.find(t=>t.id===Number(b.teacherId) && t.active===1);
      if (!teacher) throw new Error('請先選擇點名老師。');
      if (!store.classes.some(c=>c.id===classId) || !view.grades.length || !Array.isArray(b.marks)) throw new Error('點名條件有誤。');
      if ((view.session?.saved_at||null)!==(b.savedAt||null)) throw new Error('此時段已更新，請重新載入紀錄。');
      const allowed=new Set(view.students.map(s=>s.id)), seen=new Set();
      b.marks.forEach(m=>{
        const sid=Number(m.student_id);
        if (!allowed.has(sid) || seen.has(sid) || !['present','leave','absent'].includes(m.status)) throw new Error('點名資料有誤。');
        seen.add(sid);
      });
      let session=view.session;
      if (!session) {
        session={id:nextId_(store.sessions),class_id:classId,day:b.day,slot:b.slot};
        store.sessions.push(session);
      }
      session.saved_at=new Date().toISOString();
      session.teacher_id=teacher.id; session.teacher_name=teacher.name;
      writeRows_(ss,'sessions',[session]);
      const changed=[];
      b.marks.forEach(m=>{
        const sid=Number(m.student_id), old=store.marks.find(t=>t.session_id===session.id && t.student_id===sid);
        const row=old||{session_id:session.id,student_id:sid};
        row.day=session.day; row.slot=slotLabel_(session.slot);
        row.student_name=store.students.find(s=>s.id===sid).name;
        row.status=m.status; row.note=String(m.note||'').slice(0,200); changed.push(row);
        if (!old) store.marks.push(row);
      });
      writeRows_(ss,'marks',changed);
      result=sessionData_(store,classId,b.day,b.slot);
    } else throw new Error('找不到操作。');
    if (lock) {
      SpreadsheetApp.flush();
      if (['/api/attendance','/api/roster','/api/student','/api/classes'].includes(p)) updateMonthly_(ss);
    }
    return clean_(result);
  } finally { if (lock) lock.releaseLock(); }
}
