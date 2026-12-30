const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');

function fakeSpreadsheet() {
  const sheets=new Map();
  class Sheet {
    constructor(){this.rows=[];}
    getLastRow(){return this.rows.length;}
    getMaxRows(){return 1000;}
    setFrozenRows(){}
    insertRowsAfter(){}
    getRange(row,col,height,width) {
      const sheet=this;
      return {
        setNumberFormat(){return this;},setFontWeight(){return this;},
        getValues(){return Array.from({length:height},(_,i)=>Array.from({length:width},(_,j)=>sheet.rows[row-1+i]?.[col-1+j]??''));},
        getDisplayValues(){return this.getValues().map(r=>r.map(String));},
        setValues(values){
          values.forEach((r,i)=>{
            if (!sheet.rows[row-1+i]) sheet.rows[row-1+i]=[];
            r.forEach((v,j)=>{sheet.rows[row-1+i][col-1+j]=v;});
          });
          return this;
        }
      };
    }
  }
  return {getId:()=> 'test-sheet',getSheetByName:n=>sheets.get(n)||null,insertSheet:n=>{const s=new Sheet();sheets.set(n,s);return s;}};
}
test('GAS 初始化、名冊、兩次點名與衝突檢查',()=>{
  const ss=fakeSpreadsheet(), props=new Map();
  const context={
    SpreadsheetApp:{getActiveSpreadsheet:()=>ss,openById:()=>ss,flush:()=>{}},
    PropertiesService:{getScriptProperties:()=>({setProperty:(k,v)=>props.set(k,v),getProperty:k=>props.get(k)})},
    LockService:{getScriptLock:()=>({waitLock:()=>{},releaseLock:()=>{}})}
  };
  vm.createContext(context);
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../gas/Code.gs'),'utf8'),context);
  context.initialize();
  const api=(p,b)=>context.attendanceApi(p,b);
  assert.equal(api('/api/classes')[0].name,'課後照顧班');
  api('/api/roster',{classId:1,students:[{grade:1,number:'01',name:'測試一'},{grade:5,number:'01',name:'測試五'}]});
  const query=(day,slot)=>'/api/attendance?'+new URLSearchParams({classId:1,day,slot});
  const monday=api(query('2026-12-28','12:50'));
  assert.equal(monday.students.length,1);
  assert.equal(api(query('2026-12-29','12:50')).students.length,0);
  const wed=api(query('2026-12-30','12:50'));
  assert.equal(wed.students.length,2);
  const body={classId:1,day:'2026-12-30',slot:'12:50',marks:[{student_id:wed.students[0].id,status:'present'}]};
  const saved=api('/api/attendance',body);
  assert.equal(saved.marks[0].status,'present');
  assert.throws(()=>api('/api/attendance',body));
  api('/api/attendance',{...body,slot:'16:10',marks:[{student_id:wed.students[1].id,status:'leave'}]});
  const report=api('/api/report?from=2026-12-01&to=2026-12-31&classId=0');
  assert.equal(report.length,2);
  assert.equal(report[1].status,'leave');
  api('/api/attendance',{...body,savedAt:saved.session.saved_at,marks:[{student_id:wed.students[0].id,status:'leave'}]});
  assert.equal(api(query('2026-12-30','12:50')).marks[0].status,'leave');
  assert.equal(api('/api/report?from=2026-12-01&to=2026-12-31&classId=0').length,2);
  context.initialize();
  assert.equal(api('/api/roster?classId=1').length,2);
});
