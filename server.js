const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');

const dataDir = process.env.DATA_DIR || path.join(__dirname, 'data');
fs.mkdirSync(dataDir, { recursive: true });
const db = new DatabaseSync(path.join(dataDir, 'attendance.sqlite'));
db.exec(`
  CREATE TABLE IF NOT EXISTS classes (id INTEGER PRIMARY KEY, name TEXT NOT NULL UNIQUE);
  CREATE TABLE IF NOT EXISTS students (id INTEGER PRIMARY KEY, class_id INTEGER NOT NULL, number TEXT NOT NULL, name TEXT NOT NULL, active INTEGER NOT NULL DEFAULT 1);
  CREATE TABLE IF NOT EXISTS sessions (id INTEGER PRIMARY KEY, class_id INTEGER NOT NULL, day TEXT NOT NULL, slot TEXT NOT NULL, saved_at TEXT NOT NULL, UNIQUE(class_id, day, slot));
  CREATE TABLE IF NOT EXISTS marks (session_id INTEGER NOT NULL, student_id INTEGER NOT NULL, status TEXT NOT NULL, note TEXT NOT NULL DEFAULT '', PRIMARY KEY(session_id, student_id));
`);
const studentColumns = new Set(db.prepare('PRAGMA table_info(students)').all().map(c=>c.name));
if (!studentColumns.has('grade')) db.exec('ALTER TABLE students ADD COLUMN grade INTEGER NOT NULL DEFAULT 0');
if (!studentColumns.has('original_class')) db.exec("ALTER TABLE students ADD COLUMN original_class TEXT NOT NULL DEFAULT ''");
const classOrder = new Intl.Collator('zh-Hant', {numeric:true});
function sortedStudents(classId) {
  return db.prepare('SELECT * FROM students WHERE class_id=? AND active=1').all(classId).sort((a,b)=>
    (a.grade || 99)-(b.grade || 99) ||
    classOrder.compare(a.number,b.number) || a.id-b.id);
}
function studentFields(s) {
  const grade = Number(s.grade || 0), original_class = String(s.original_class || '').trim();
  const number = String(s.number || '').trim(), name = String(s.name || '').trim();
  if (!Number.isInteger(grade) || grade < 0 || grade > 6 || original_class.length > 30 ||
      !number || number.length > 12 || !name || name.length > 60 ||
      (original_class && !grade)) {
    throw new Error('請填寫有效的年級、座號與姓名');
  }
  return {grade, original_class, number, name};
}
function sameSeat(a,b) {
  const equalNumber = /^\d+$/.test(a.number) && /^\d+$/.test(b.number) ? Number(a.number)===Number(b.number) : a.number===b.number;
  return a.grade === b.grade && equalNumber;
}
function scheduledGrades(day, slot) {
  const date = new Date(day+'T12:00:00Z');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day || '') || !Number.isFinite(date.getTime()) || date.toISOString().slice(0,10)!==day) return [];
  const weekday = date.getUTCDay();
  if (weekday < 1 || weekday > 5) return [];
  if (slot === '16:10') return [1,2,3,4,5,6];
  if (slot !== '12:50') return [];
  return [1,2,3,4,5,6].filter(grade=>
    grade <= 2 ? [1,3,4,5].includes(weekday) :
    grade <= 4 ? [3,5].includes(weekday) : weekday === 3);
}
function today() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
}
if (!db.prepare('SELECT id FROM classes LIMIT 1').get()) {
  const addClass = db.prepare('INSERT INTO classes (name) VALUES (?)');
  const addStudent = db.prepare('INSERT INTO students (class_id, number, name) VALUES (?, ?, ?)');
  const groups = [
    ['示範 A 班', ['林芷晴','陳柏宇','王品妍','張宥辰','李沐恩','黃子翔','吳語彤','劉承叡','蔡宜庭','楊昱安','許心妤','鄭宇軒','謝雨柔','郭立辰','洪婕妤','曾俊皓']],
    ['示範 B 班', ['周予涵','徐以樂','何奕廷','江采蓁','葉承恩','蘇品睿','莊雅晴','呂冠宇','羅宥心','高宇謙','方若安','邱子宸']]
  ];
  for (const [name, students] of groups) {
    const id = Number(addClass.run(name).lastInsertRowid);
    students.forEach((s, i) => addStudent.run(id, String(i+1).padStart(2,'0'), s));
  }
}
if (!studentColumns.has('grade')) {
  const demo = db.prepare("SELECT s.id FROM students s JOIN classes c ON c.id=s.class_id WHERE c.name IN ('示範 A 班','示範 B 班') AND s.grade=0 ORDER BY s.class_id,CAST(s.number AS INTEGER)").all();
  const update = db.prepare('UPDATE students SET grade=?, original_class=? WHERE id=?');
  demo.forEach((s,i)=>update.run(1+Math.floor(i/8)%6, ['甲班','乙班'][Math.floor(i/4)%2],s.id));
}
const statuses = ['present', 'absent', 'leave'];
function json(res, code, value) {
  res.writeHead(code, { 'Content-Type': 'application/json; charset=utf-8' });
  res.end(JSON.stringify(value));
}
async function body(req) {
  let s = '';
  for await (const chunk of req) { s += chunk; if (s.length > 1000000) throw new Error('資料量過大'); }
  return JSON.parse(s || '{}');
}
function sessionData(classId, day, slot) {
  const session = findSession(classId, day, slot);
  const allStudents = sortedStudents(classId);
  const grades = scheduledGrades(day,slot);
  const students = allStudents.filter(s=>grades.includes(s.grade));
  const ids = new Set(students.map(s=>s.id));
  const marks = session ? db.prepare('SELECT m.student_id, m.status, m.note FROM marks m WHERE m.session_id=?').all(session.id).filter(m=>ids.has(m.student_id)) : [];
  return { session: session || null, marks, students, grades, unassigned:allStudents.filter(s=>!s.grade).length };
}
function findSession(classId, day, slot) {
  const select = db.prepare('SELECT * FROM sessions WHERE class_id=? AND day=? AND slot=?');
  return select.get(classId,day,slot) || (slot==='16:10' ? select.get(classId,day,'15:50') : null);
}
const server = http.createServer(async (req, res) => {
  try {
    const url = new URL(req.url, 'http://localhost');
    const p = url.pathname;
    if (p === '/api/classes' && req.method === 'GET') {
      return json(res, 200, db.prepare('SELECT c.*, COUNT(s.id) AS count FROM classes c LEFT JOIN students s ON s.class_id=c.id AND s.active=1 GROUP BY c.id ORDER BY c.id').all());
    }
    if (p === '/api/classes' && req.method === 'POST') {
      const b = await body(req); const name = String(b.name || '').trim();
      if (!name || name.length > 60) throw new Error('請填寫班級名稱');
      const id = Number(db.prepare('INSERT INTO classes(name) VALUES (?)').run(name).lastInsertRowid);
      return json(res, 200, { id });
    }
    if (p === '/api/roster' && req.method === 'GET') {
      return json(res, 200, sortedStudents(Number(url.searchParams.get('classId'))));
    }
    if (p === '/api/roster' && req.method === 'POST') {
      const b = await body(req); const classId = Number(b.classId);
      if (!db.prepare('SELECT id FROM classes WHERE id=?').get(classId)) throw new Error('找不到班級');
      if (!Array.isArray(b.students) || !b.students.length) throw new Error('請填寫學生資料');
      const entries = b.students.map(studentFields);
      const existing = sortedStudents(classId);
      for (const entry of entries) {
        if (existing.some(s=>sameSeat(s,entry))) throw new Error('同一年級的座號不可重複');
        existing.push(entry);
      }
      db.exec('BEGIN');
      try { const insert = db.prepare('INSERT INTO students(class_id, number, name, grade, original_class) VALUES (?,?,?,?,?)'); entries.forEach(s => insert.run(classId,s.number,s.name,s.grade,s.original_class)); db.exec('COMMIT'); }
      catch (e) { db.exec('ROLLBACK'); throw e; }
      return json(res, 200, { added: entries.length });
    }
    if (p === '/api/student' && req.method === 'POST') {
      const b = await body(req); const student = db.prepare('SELECT * FROM students WHERE id=? AND active=1').get(Number(b.id));
      if (!student) throw new Error('找不到學生');
      if (b.archive) db.prepare('UPDATE students SET active=0 WHERE id=?').run(student.id);
      else {
        const entry = studentFields({...student,...b});
        if (sortedStudents(student.class_id).some(s=>s.id!==student.id && sameSeat(s,entry))) throw new Error('同一年級的座號已存在');
        db.prepare('UPDATE students SET number=?, name=?, grade=?, original_class=? WHERE id=?').run(entry.number,entry.name,entry.grade,entry.original_class,student.id);
      }
      return json(res, 200, { ok: true });
    }
    if (p === '/api/attendance' && req.method === 'GET') {
      return json(res, 200, sessionData(Number(url.searchParams.get('classId')), url.searchParams.get('day'), url.searchParams.get('slot')));
    }
    if (p === '/api/attendance' && req.method === 'POST') {
      const b = await body(req); const classId = Number(b.classId);
      if (!db.prepare('SELECT id FROM classes WHERE id=?').get(classId) || !/^\d{4}-\d{2}-\d{2}$/.test(b.day) || !['12:50','16:10'].includes(b.slot)) throw new Error('點名條件有誤');
      if (!Array.isArray(b.marks)) throw new Error('點名資料有誤');
      const previous = findSession(classId,b.day,b.slot);
      if ((previous?.saved_at || null) !== (b.savedAt || null)) throw new Error('此時段已由其他人更新。請重新載入並確認紀錄後再儲存。');
      const grades = scheduledGrades(b.day,b.slot);
      const ids = new Set(sortedStudents(classId).filter(s=>grades.includes(s.grade)).map(s=>s.id));
      if (b.marks.some(m => !ids.has(Number(m.student_id)) || !statuses.includes(m.status))) throw new Error('點名資料有誤');
      db.exec('BEGIN');
      try {
        const savedAt=new Date().toISOString();
        if (previous) db.prepare('UPDATE sessions SET saved_at=? WHERE id=?').run(savedAt,previous.id);
        else db.prepare('INSERT INTO sessions(class_id,day,slot,saved_at) VALUES (?,?,?,?)').run(classId,b.day,b.slot,savedAt);
        const session = findSession(classId,b.day,b.slot);
        const remove = db.prepare('DELETE FROM marks WHERE session_id=? AND student_id=?');
        ids.forEach(id=>remove.run(session.id,id));
        const insert = db.prepare('INSERT INTO marks(session_id,student_id,status,note) VALUES (?,?,?,?)');
        b.marks.forEach(m => insert.run(session.id,Number(m.student_id),m.status,String(m.note || '').slice(0,200)));
        db.exec('COMMIT');
      } catch (e) { db.exec('ROLLBACK'); throw e; }
      return json(res, 200, sessionData(classId,b.day,b.slot));
    }
    if (p === '/api/report' && req.method === 'GET') {
      const from = url.searchParams.get('from'), to = url.searchParams.get('to'), classId = Number(url.searchParams.get('classId'));
      const rows = db.prepare(`SELECT se.day,se.slot,se.saved_at,c.name AS class_name, st.number,st.name,st.grade, m.status,m.note FROM sessions se JOIN classes c ON c.id=se.class_id JOIN marks m ON m.session_id=se.id JOIN students st ON st.id=m.student_id WHERE se.day BETWEEN ? AND ? AND (?=0 OR se.class_id=?) ORDER BY se.day DESC,se.slot,c.id,CASE WHEN st.grade=0 THEN 99 ELSE st.grade END,CAST(st.number AS INTEGER),st.number`).all(from,to,classId,classId);
      return json(res, 200, rows);
    }
    const files = { '/': ['index.html','text/html'], '/app.js': ['app.js','text/javascript'], '/style.css': ['style.css','text/css'] };
    if (req.method === 'GET' && files[p]) {
      const [file, type] = files[p]; res.writeHead(200, { 'Content-Type': `${type}; charset=utf-8` });
      return res.end(fs.readFileSync(path.join(__dirname,'public',file)));
    }
    json(res, 404, { error: '找不到頁面' });
  } catch (e) { json(res, 400, { error: e.message || '操作失敗' }); }
});
const port = Number(process.env.PORT || 3000);
server.listen(port, process.env.HOST || '127.0.0.1', () => console.log(`課後班點名系統已啟動：http://localhost:${server.address().port}`));
