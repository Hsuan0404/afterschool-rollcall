const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');

test('網頁版本機儲存與每週排程',()=>{
  const values=new Map();
  const localStorage={getItem:k=>values.get(k)||null,setItem:(k,v)=>values.set(k,v)};
  const window={};
  const document={createElement:()=>({}),querySelector:()=>({before:()=>{}})};
  vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../scripts/local-adapter.js'),'utf8'),{
    window,document,location:{pathname:'/afterschool-rollcall/'},localStorage,URL,Intl,Date,Set,JSON,Number,Math,String
  });
  const api=window.localAttendanceApi;
  const get=(day,slot)=>api('/api/attendance?'+new URLSearchParams({classId:1,day,slot}));
  assert.deepEqual(Array.from(get('2026-12-28','12:50').grades),[1,2]);
  assert.deepEqual(Array.from(get('2026-12-29','12:50').grades),[]);
  assert.deepEqual(Array.from(get('2026-12-30','12:50').grades),[1,2,3,4,5,6]);
  const first=get('2026-12-30','12:50');
  const student_id=first.students[0].id;
  api('/api/attendance',{classId:1,day:'2026-12-30',slot:'12:50',marks:[{student_id,status:'leave',note:'測試'}]});
  assert.equal(get('2026-12-30','12:50').marks[0].status,'leave');
  assert.equal(get('2026-12-30','15:50').marks.length,0);
  const report=api('/api/report?from=2026-12-01&to=2026-12-31&classId=0');
  assert.equal(report.length,1);
  assert.equal(report[0].note,'測試');
  assert.throws(()=>api('/api/attendance',{classId:1,day:'2026-12-30',slot:'12:50',marks:[{student_id,status:'present'}]}));
});
