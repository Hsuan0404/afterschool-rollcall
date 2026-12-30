// Browser-only data store for the GitHub Pages edition.
(() => {
  const key = 'afterschool-rollcall:v1:'+location.pathname.replace(/(?:index\.html)?$/,'').replace(/\/$/,'');
  const order = new Intl.Collator('zh-Hant',{numeric:true});
  const statuses = ['present','leave','absent'];
  const nextId = list => Math.max(0,...list.map(x=>x.id))+1;
  function initial() {
    const names = ['林芷晴','陳柏宇','王品妍','張宥辰','李沐恩','黃子翔','吳語彤','劉承叡','蔡宜庭','楊昱安','許心妤','鄭宇軒'];
    return {version:1,classes:[{id:1,name:'課後照顧班'}],
      students:names.map((name,i)=>({id:i+1,class_id:1,grade:Math.floor(i/2)+1,number:String(i%2+1).padStart(2,'0'),name,active:1})),sessions:[]};
  }
  function read() {
    const raw=localStorage.getItem(key);
    if (raw) return JSON.parse(raw);
    const data=initial(); write(data); return data;
  }
  function write(data) { localStorage.setItem(key,JSON.stringify(data)); }
  function grades(day,slot) {
    const d=new Date(day+'T12:00:00Z');
    if (!Number.isFinite(d.getTime()) || d.toISOString().slice(0,10)!==day) return [];
    const w=d.getUTCDay();
    if (w<1 || w>5) return [];
    if (slot==='16:10') return [1,2,3,4,5,6];
    if (slot!=='12:50') return [];
    return [1,2,3,4,5,6].filter(g=>g<=2?[1,3,4,5].includes(w):g<=4?[3,5].includes(w):w===3);
  }
  function roster(data,id) {
    return data.students.filter(s=>s.class_id===id && s.active).sort((a,b)=>
      (a.grade||99)-(b.grade||99) || order.compare(a.number,b.number) || a.id-b.id);
  }
  function fields(s) {
    const grade=Number(s.grade), number=String(s.number||'').trim(), name=String(s.name||'').trim();
    if (!Number.isInteger(grade) || grade<1 || grade>6 || !number || number.length>12 || !name || name.length>60)
      throw new Error('請填寫有效的年級、座號與姓名');
    return {grade,number,name};
  }
  function sameSeat(a,b) {
    return a.grade===b.grade && (/^\d+$/.test(a.number) && /^\d+$/.test(b.number) ? Number(a.number)===Number(b.number) : a.number===b.number);
  }
  function sessionData(data,id,day,slot) {
    const all=roster(data,id), eligible=grades(day,slot), students=all.filter(s=>eligible.includes(s.grade));
    const matches=s=>s.class_id===id && s.day===day;
    const session=data.sessions.find(s=>matches(s) && s.slot===slot) ||
      (slot==='16:10' ? data.sessions.find(s=>matches(s) && s.slot==='15:50') : null);
    const ids=new Set(students.map(s=>s.id));
    return {session:session?{id:session.id,saved_at:session.saved_at}:null,students,grades:eligible,
      unassigned:all.filter(s=>!s.grade).length,marks:(session?.marks||[]).filter(m=>ids.has(m.student_id))};
  }
  window.localAttendanceApi = (path,b) => {
    const u=new URL(path,'https://local.invalid'), p=u.pathname, q=u.searchParams, data=read();
    const id=Number(q.get('classId'));
    if (b===undefined) {
      if (p==='/api/classes') return data.classes.map(c=>({...c,count:roster(data,c.id).length}));
      if (p==='/api/roster') return roster(data,id);
      if (p==='/api/attendance') return sessionData(data,id,q.get('day'),q.get('slot'));
      if (p==='/api/report') {
        const rows=[];
        data.sessions.filter(s=>s.day>=q.get('from') && s.day<=q.get('to') && (!id || s.class_id===id)).forEach(s=>{
          s.marks.forEach(m=>{
            const student=data.students.find(t=>t.id===m.student_id), group=data.classes.find(c=>c.id===s.class_id);
            if (student && group) rows.push({day:s.day,slot:s.slot,class_name:group.name,grade:student.grade,number:student.number,name:student.name,status:m.status,note:m.note});
          });
        });
        return rows.sort((a,b)=>b.day.localeCompare(a.day) || a.slot.localeCompare(b.slot) || a.class_name.localeCompare(b.class_name) || a.grade-b.grade || order.compare(a.number,b.number));
      }
    } else if (p==='/api/classes') {
      const name=String(b.name||'').trim();
      if (!name || name.length>60 || data.classes.some(c=>c.name===name)) throw new Error('請填寫未使用的課後班名稱');
      const newId=nextId(data.classes); data.classes.push({id:newId,name}); write(data); return {id:newId};
    } else if (p==='/api/roster') {
      const group=Number(b.classId);
      if (!data.classes.some(c=>c.id===group) || !Array.isArray(b.students) || !b.students.length) throw new Error('請選擇課後班並填寫學生');
      const existing=roster(data,group), entries=b.students.map(fields);
      for (const entry of entries) {
        if (existing.some(s=>sameSeat(s,entry))) throw new Error('同年級座號不可重複');
        existing.push(entry);
      }
      entries.forEach(s=>data.students.push({...s,id:nextId(data.students),class_id:group,active:1}));
      write(data); return {added:entries.length};
    } else if (p==='/api/student') {
      const s=data.students.find(t=>t.id===Number(b.id) && t.active);
      if (!s) throw new Error('找不到學生');
      if (b.archive) s.active=0;
      else {
        const entry=fields(b);
        if (roster(data,s.class_id).some(t=>t.id!==s.id && sameSeat(t,entry))) throw new Error('同年級座號不可重複');
        Object.assign(s,entry);
      }
      write(data); return {ok:true};
    } else if (p==='/api/attendance') {
      const group=Number(b.classId), allowed=sessionData(data,group,b.day,b.slot);
      if (!data.classes.some(c=>c.id===group) || !allowed.grades.length || !Array.isArray(b.marks)) throw new Error('本日沒有可儲存的點名時段');
      if ((allowed.session?.saved_at||null)!==(b.savedAt||null)) throw new Error('紀錄已更新，請重新載入');
      const ids=new Set(allowed.students.map(s=>s.id));
      if (b.marks.some(m=>!ids.has(Number(m.student_id)) || !statuses.includes(m.status))) throw new Error('點名資料有誤');
      let session=data.sessions.find(s=>s.id===allowed.session?.id);
      if (!session) {
        session={id:nextId(data.sessions),class_id:group,day:b.day,slot:b.slot,marks:[]};
        data.sessions.push(session);
      }
      session.marks=session.marks.filter(m=>!ids.has(m.student_id)).concat(b.marks.map(m=>({student_id:Number(m.student_id),status:m.status,note:String(m.note||'').slice(0,200)})));
      session.saved_at=new Date().toISOString(); write(data); return sessionData(data,group,b.day,b.slot);
    }
    throw new Error('找不到資料');
  };
  window.localAttendanceBackup = {
    download() {
      const url=URL.createObjectURL(new Blob([JSON.stringify(read(),null,2)],{type:'application/json'}));
      const a=document.createElement('a'); a.href=url; a.download='課後班點名備份.json'; a.click();
      setTimeout(()=>URL.revokeObjectURL(url),1000);
    },
    async restore(file) {
      const d=JSON.parse(await file.text());
      if (d.version!==1 || !Array.isArray(d.classes) || !d.classes.length || !Array.isArray(d.students) || !Array.isArray(d.sessions) ||
        d.classes.some(c=>!Number.isInteger(c.id) || typeof c.name!=='string') ||
        d.students.some(s=>!Number.isInteger(s.id) || !d.classes.some(c=>c.id===s.class_id) || !Number.isInteger(s.grade) || typeof s.name!=='string' || typeof s.number!=='string') ||
        d.sessions.some(s=>!Array.isArray(s.marks) || !d.classes.some(c=>c.id===s.class_id) ||
          s.marks.some(m=>!d.students.some(t=>t.id===m.student_id) || !statuses.includes(m.status))))
        throw new Error('備份格式不正確');
      write(d);
    }
  };
  const banner=document.createElement('div');
  banner.className='local-banner';
  banner.textContent='網頁版 · 資料僅儲存在目前瀏覽器，各裝置不會自動同步。請定期至學生名冊下載備份。';
  document.querySelector('#main').before(banner);
})();
