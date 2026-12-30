const test = require('node:test');
const assert = require('node:assert/strict');
const { spawn } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

test('兩時段點名、更新、報表與名冊', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'attendance-test-'));
  const child = spawn(process.execPath, ['server.js'], {
    cwd: path.join(__dirname, '..'),
    env: {...process.env, DATA_DIR:dir, PORT:'0', HOST:'127.0.0.1'},
    stdio:['ignore','pipe','pipe']
  });
  const exited = new Promise(resolve => child.once('exit', resolve));
  try {
    const port = await new Promise((resolve,reject)=>{
      let output = '';
      const timeout = setTimeout(()=>reject(new Error('啟動逾時')),10000);
      child.stdout.on('data',chunk=>{
        output += chunk;
        const match = output.match(/localhost:(\d+)/);
        if (match) { clearTimeout(timeout); resolve(Number(match[1])); }
      });
      child.once('error',err=>{clearTimeout(timeout);reject(err);});
      child.once('exit',code=>{clearTimeout(timeout);reject(new Error('服務結束 '+code));});
    });
    const base = 'http://127.0.0.1:'+port;
    async function request(route, data) {
      const res = await fetch(base+route,data === undefined ? {} : {method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(data)});
      return {ok:res.ok, body:await res.json()};
    }
    const classes = (await request('/api/classes')).body;
    assert.equal(classes.length,2);
    const classId = classes[0].id, day = '2026-12-30';
    const query = slot => '/api/attendance?'+new URLSearchParams({classId,day,slot});
    const initial = (await request(query('12:50'))).body;
    const student_id = initial.students[0].id;
    const first = {classId,day,slot:'12:50',marks:[{student_id,status:'present',note:'測試備註'}]};
    const saved = await request('/api/attendance',first);
    assert.equal(saved.ok,true);
    assert.equal(saved.body.marks[0].status,'present');
    assert.equal((await request('/api/attendance',first)).ok,false, '舊版本不可覆蓋新紀錄');
    assert.equal((await request(query('16:10'))).body.session,null);
    assert.equal((await request('/api/attendance',{...first,slot:'16:10',marks:[{student_id,status:'leave'}]})).ok,true);
    let rows = (await request('/api/report?'+new URLSearchParams({from:day,to:day,classId}))).body;
    assert.equal(rows.length,2);
    assert.deepEqual(rows.map(r=>r.status),['present','leave']);
    assert.equal((await request('/api/student',{id:student_id,archive:true})).ok,true);
    const current = (await request(query('12:50'))).body;
    const nextId = current.students[0].id;
    assert.equal((await request('/api/attendance',{classId,day,slot:'12:50',savedAt:current.session.saved_at,marks:[{student_id:nextId,status:'absent'}]})).ok,true);
    rows = (await request('/api/report?'+new URLSearchParams({from:day,to:day,classId}))).body;
    assert.equal(rows.length,3, '移出名冊後保留歷史紀錄');
    const added = await request('/api/classes',{name:'測試班'});
    assert.equal(added.ok,true);
    assert.equal((await request('/api/roster',{classId:added.body.id,students:[{number:'01',name:'測試學生'}]})).ok,true);
    assert.equal((await request('/api/roster',{classId:added.body.id,students:[{number:'01',name:'重複座號'}]})).ok,false);
    const grouped = await request('/api/classes',{name:'排序測試班'});
    const groupedId = grouped.body.id;
    const entries = [
      {grade:4,original_class:'甲班',number:'01',name:'四年級'},
      {grade:2,number:'03',name:'二年三'},
      {grade:2,number:'02',name:'二年二'},
      {grade:2,original_class:'甲班',number:'01',name:'二年甲一'}
    ];
    assert.equal((await request('/api/roster',{classId:groupedId,students:entries})).ok,true);
    const roster = (await request('/api/roster?classId='+groupedId)).body;
    assert.deepEqual(roster.map(s=>s.name),['二年甲一','二年二','二年三','四年級']);
    assert.equal((await request('/api/roster',{classId:groupedId,students:[{grade:2,number:'1',name:'重複'}]})).ok,false);
    assert.equal((await request('/api/student',{id:roster[0].id,grade:3,number:'01',name:'更新'})).ok,true);
    assert.equal((await request('/api/roster?classId='+groupedId)).body[2].name,'更新');
    const scheduleClass = (await request('/api/classes',{name:'每週規則測試'})).body.id;
    assert.equal((await request('/api/roster',{classId:scheduleClass,students:Array.from({length:6},(_,i)=>({grade:i+1,number:'01',name:'年級'+(i+1)}))})).ok,true);
    const days = ['2026-12-28','2026-12-29','2026-12-30','2026-12-31','2027-01-01','2027-01-02','2027-01-03'];
    const expected = [[1,2],[ ],[1,2,3,4,5,6],[1,2],[1,2,3,4],[],[]];
    for (let i=0;i<days.length;i++) {
      const getSlot = slot=>request('/api/attendance?'+new URLSearchParams({classId:scheduleClass,day:days[i],slot}));
      const firstSlot = (await getSlot('12:50')).body;
      const secondSlot = (await getSlot('16:10')).body;
      assert.deepEqual(firstSlot.grades,expected[i],days[i]+' 第一次');
      assert.deepEqual(firstSlot.students.map(s=>s.grade),expected[i]);
      assert.deepEqual(secondSlot.grades,i<5?[1,2,3,4,5,6]:[],days[i]+' 第二次');
    }
    assert.equal((await fetch(base+'/')).status,200);
    assert.equal((await fetch(base+'/app.js')).status,200);
    assert.equal((await fetch(base+'/style.css')).status,200);
  } finally {
    child.kill();
    await exited;
    for (const file of fs.readdirSync(dir)) fs.unlinkSync(path.join(dir,file));
    fs.rmdirSync(dir);
  }
});
