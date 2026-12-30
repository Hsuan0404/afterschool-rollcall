// Run initialize once from the spreadsheet-bound Apps Script editor.
const TABLES = {
  classes:{name:'課後班', columns:['id','name'], numbers:['id']},
  students:{name:'學生名冊', columns:['id','class_id','grade','number','name','active'], numbers:['id','class_id','grade','active']},
  sessions:{name:'點名場次', columns:['id','class_id','day','slot','saved_at'], numbers:['id','class_id']},
  marks:{name:'點名明細', columns:['session_id','student_id','status','note'], numbers:['session_id','student_id']}
};

function initialize() {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('請從 Google 試算表的 Apps Script 編輯器執行初始化。');
  Object.keys(TABLES).forEach(key=>{
    const t=TABLES[key], sheet=ss.getSheetByName(t.name) || ss.insertSheet(t.name);
    if (sheet.getLastRow()===0) {
      sheet.getRange(1,1,1,t.columns.length).setValues([t.columns]);
      sheet.setFrozenRows(1);
      sheet.getRange(1,1,1,t.columns.length).setFontWeight('bold');
    } else {
      const header=sheet.getRange(1,1,1,t.columns.length).getDisplayValues()[0];
      if (header.join('|')!==t.columns.join('|')) throw new Error('工作表欄位不符：'+t.name);
    }
    // Keep seat numbers and ISO dates as text in Sheets.
    const rows=sheet.getMaxRows();
    t.columns.forEach((col,i)=>{
      if (['number','day','slot','saved_at','name','status','note'].includes(col))
        sheet.getRange(1,i+1,rows,1).setNumberFormat('@');
    });
  });
  PropertiesService.getScriptProperties().setProperty('ATTENDANCE_SHEET_ID',ss.getId());
  if (ss.getSheetByName(TABLES.classes.name).getLastRow()===1)
    ss.getSheetByName(TABLES.classes.name).getRange(2,1,1,2).setValues([[1,'課後照顧班']]);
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
  const store={classes:[],students:[],sessions:[],marks:[]};
  Object.keys(TABLES).forEach(key=>{
    if (keys && !keys.includes(key)) return;
    const t=TABLES[key], sheet=ss.getSheetByName(t.name);
    if (!sheet) throw new Error('找不到工作表：'+t.name);
    const n=sheet.getLastRow();
    store[key]=n<2?[]:sheet.getRange(2,1,n-1,t.columns.length).getValues().map((row,i)=>{
      const obj={_row:i+2};
      t.columns.forEach((col,j)=>{ obj[col]=t.numbers.includes(col)?Number(row[j]||0):String(row[j]??''); });
      return obj;
    }).filter(row=>t.numbers.length && row[t.numbers[0]]>0);
  });
  return store;
}
function writeRows_(ss,key,rows) {
  if (!rows.length) return;
  const t=TABLES[key], sheet=ss.getSheetByName(t.name);
  const values=r=>t.columns.map(c=>r[c]??'');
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
      writeRows_(ss,'sessions',[session]);
      const changed=[];
      b.marks.forEach(m=>{
        const sid=Number(m.student_id), old=store.marks.find(t=>t.session_id===session.id && t.student_id===sid);
        const row=old||{session_id:session.id,student_id:sid};
        row.status=m.status; row.note=String(m.note||'').slice(0,200); changed.push(row);
        if (!old) store.marks.push(row);
      });
      writeRows_(ss,'marks',changed);
      result=sessionData_(store,classId,b.day,b.slot);
    } else throw new Error('找不到操作。');
    if (lock) SpreadsheetApp.flush();
    return clean_(result);
  } finally { if (lock) lock.releaseLock(); }
}
