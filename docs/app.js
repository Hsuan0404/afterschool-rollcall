const icons = {
  clipboard:'<rect x="5" y="4" width="14" height="17" rx="2"/><rect x="9" y="2" width="6" height="4" rx="1"/><path d="m8 13 3 3 5-6"/>',
  chart:'<path d="M4 20h16M7 16v-5m5 5V5m5 11V8"/>',
  users:'<path d="M16 20v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2"/><circle cx="10" cy="7" r="4"/><path d="M17 4a4 4 0 0 1 0 8m3 8v-2a4 4 0 0 0-3-4"/>',
  school:'<path d="m3 10 9-7 9 7M5 9v12h14V9M9 21v-7h6v7M10 8h4"/>',
  calendar:'<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M7 3v4m10-4v4M3 10h18"/>',
  clock:'<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
  search:'<circle cx="10.5" cy="10.5" r="6.5"/><path d="m16 16 5 5"/>',
  check:'<path d="m4 12 5 5L20 6"/>',
  cross:'<path d="m6 6 12 12M18 6 6 18"/>',
  leave:'<rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 9h6m-6 4h6"/>',
  note:'<path d="M14 4H6a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-8M13 13l1-4 5-5 3 3-5 5z"/>',
  info:'<circle cx="12" cy="12" r="9"/><path d="M12 11v5m0-9h.01"/>',
  save:'<path d="M5 3h12l4 4v14H3V3zM7 3v6h9V3M7 21v-8h10v8"/>',
  download:'<path d="M12 3v12m-5-5 5 5 5-5M4 17v4h16v-4"/>',
  plus:'<path d="M12 4v16M4 12h16"/>',
  list:'<path d="M9 6h12M9 12h12M9 18h12M3 6h2m-2 6h2m-2 6h2"/>'
};
const ico = name => `<svg class="ico" viewBox="0 0 24 24" aria-hidden="true">${icons[name] || ''}</svg>`;
const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const localDay = (d = new Date()) => `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
const labels = {present:'出席', absent:'缺席', leave:'請假', pending:'未點名'};
const markIcons = {present:'check', leave:'cross'};
const gradeName = s => s.grade ? `${s.grade} 年級` : '未設定年級';
const gradeList = grades => {
  if (!grades?.length) return '今日無需點名';
  if (grades.length===6) return '一至六年級';
  const names = ['','一','二','三','四','五','六'];
  return grades.map(n=>names[n]).join('、')+'年級';
};
const gradeOptions = selected => '<option value="">請選擇年級</option>'+Array.from({length:6},(_,i)=>i+1)
  .map(n=>`<option value="${n}" ${Number(selected)===n?'selected':''}>${n} 年級</option>`).join('');
const pages = {attendance:['點名作業','clipboard'], reports:['統計報表','chart'], roster:['學生名冊','users']};
const state = {page:'attendance', classes:[], classId:0, day:localDay(), slot:'12:50', students:[], marks:new Map(), sessions:{}, dirty:false, query:'', reportFrom:localDay().slice(0,8)+'01', reportTo:localDay(), reportClass:0, reportRows:[]};
const main = document.querySelector('#main');
const modal = document.querySelector('#modal');
let toastTimer;
function toast(message) {
  const el = document.querySelector('#toast'); el.textContent = message; el.classList.add('show');
  clearTimeout(toastTimer); toastTimer = setTimeout(() => el.classList.remove('show'), 3200);
}
async function api(path, data) {
  if (window.localAttendanceApi) return window.localAttendanceApi(path,data);
  const response = await fetch(path, data === undefined ? {} : {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(data)});
  const result = await response.json();
  if (!response.ok) throw new Error(result.error || '操作失敗');
  return result;
}
async function refreshClasses() {
  state.classes = await api('/api/classes');
  if (!state.classes.some(c => c.id === state.classId)) state.classId = state.classes[0]?.id || 0;
}
function navigation() {
  document.querySelector('#nav').innerHTML = Object.entries(pages).map(([key,[label,icon]]) =>
    `<button class="nav-item ${state.page===key?'active':''}" data-nav="${key}" ${state.page===key?'aria-current="page"':''}>${ico(icon)}${label}</button>`).join('');
  document.querySelector('#crumb').textContent = pages[state.page][0];
}
function classOptions(selected, all = false) {
  return (all ? `<option value="0" ${selected===0?'selected':''}>全部班級</option>` : '') +
    state.classes.map(c => `<option value="${c.id}" ${c.id===selected?'selected':''}>${esc(c.name)}</option>`).join('');
}
function classPicker() {
  return `<div class="class-picker"><label class="field-label" for="classSelect">選擇課後班</label><select id="classSelect" class="control">${classOptions(state.classId)}</select></div>`;
}
function dateField() {
  return `<div class="date-field">${ico('calendar')}<input id="daySelect" type="date" aria-label="點名日期" value="${state.day}"></div>`;
}
function head(kicker, title, desc, right='') {
  return `<div class="page-head"><div><div class="eyebrow">${kicker}</div><h1>${title}</h1><p class="subtitle">${desc}</p></div>${right}</div>`;
}
function canLeave() {
  return !state.dirty || window.confirm('目前有尚未儲存的點名變更，確定要放棄這些變更嗎？');
}
async function loadAttendance(autoSelect=false) {
  const results = await Promise.all(['12:50','15:50'].map(slot =>
    api('/api/attendance?'+new URLSearchParams({classId:state.classId,day:state.day,slot}))));
  state.sessions = Object.fromEntries(['12:50','15:50'].map((s,i)=>[s,results[i]]));
  if (autoSelect) state.slot = results[0].students.length ? '12:50' : '15:50';
  const current = state.sessions[state.slot];
  state.students = current.students;
  state.marks = new Map(current.marks.map(m=>[m.student_id,{status:m.status,note:m.note}]));
  state.dirty = false; state.query = '';
}
function counts() {
  const c = {present:0,absent:0,leave:0,pending:0};
  state.students.forEach(s => c[state.marks.get(s.id)?.status || 'pending']++);
  return c;
}
function slotCards() {
  return ['12:50','15:50'].map((slot,i)=>{
    const data = state.sessions[slot];
    const n = data?.marks.length || 0, total = data?.students.length || 0;
    const tag = !total ? '無應點名學生' : data?.session ? (n===total?'已完成':'部分完成') : '尚未儲存';
    return `<button class="slot ${state.slot===slot?'selected':''}" data-slot="${slot}" aria-pressed="${state.slot===slot}">
      <span class="slot-icon">${ico('clock')}</span><span><div class="slot-time">${slot}</div><div class="slot-desc">第 ${i+1} 次點名 · ${gradeList(data?.grades)}</div></span>
      <span class="slot-tag">${tag}</span></button>`;
  }).join('');
}
function renderAttendance() {
  document.body.dataset.theme = state.slot==='12:50' ? 'morning' : 'afternoon';
  const unassigned = state.sessions[state.slot]?.unassigned || 0;
  main.innerHTML = head('每日作業','每日點名作業','依星期及年級自動列出本時段應點名學生。',dateField()) +
    `<div class="context-row"><span class="section-caption">點名時段</span>${classPicker()}</div>
    <div class="slots" id="slots">${slotCards()}</div>
    ${unassigned?`<div class="schedule-warning">有 ${unassigned} 位學生尚未設定年級，請至「學生名冊」補上年級後才會列入點名。</div>`:''}
    <div class="content-grid">
      <section class="card">
        <div class="card-head"><div class="card-title-row"><h2>學生點名表</h2><span class="count-pill">共 ${state.students.length} 人</span></div>
          <div class="toolbar"><label class="search">${ico('search')}<input id="search" placeholder="搜尋姓名、年級或座號" aria-label="搜尋姓名、年級或座號" value="${esc(state.query)}"></label>
          <button class="btn btn-outline" data-action="all-present" ${state.students.length?'':'disabled'}>${ico('check')}全部出席</button></div>
        </div>
        <div class="table-wrap"><table class="roster-table"><thead><tr><th>年級</th><th>座號</th><th>學生姓名</th><th>點名狀態</th><th>備註</th></tr></thead><tbody id="studentRows"></tbody></table></div>
        <div class="save-bar"><div class="save-hint" id="saveHint"></div><button class="btn btn-primary" data-action="save">${ico('save')}儲存點名</button></div>
      </section>
      <aside class="summary-area"><section class="card summary-card" id="summary"></section>
        <div class="tip">${ico('info')}<div><strong>點名小提醒</strong><p>可先選「全部出席」，再調整請假。完成後記得儲存，每個時段會分別記錄。</p></div></div>
        <details class="card schedule-details"><summary>每週點名規則</summary>
          <p>一、二年級　週一、三、四、五點兩次，週二點第二次。</p>
          <p>三、四年級　週三、五點兩次，週一、二、四點第二次。</p>
          <p>五、六年級　週三點兩次，週一、二、四、五點第二次。</p>
          <p>週末不安排點名。</p></details>
      </aside>
    </div>`;
  renderRows(); renderSummary();
}
function renderRows() {
  const q = state.query.trim().toLowerCase();
  const list = state.students.filter(s => !q || s.name.toLowerCase().includes(q) || s.number.includes(q) || gradeName(s).includes(q));
  document.querySelector('#studentRows').innerHTML = list.map(s=>{
    const mark = state.marks.get(s.id);
    return `<tr class="student-row ${mark?.status || ''}"><td class="class-cell">${esc(gradeName(s))}</td><td class="seat">${esc(s.number)}</td><td class="student-name">${esc(s.name)}</td><td><div class="status-group">
      ${['present','leave'].map(status=>`<button class="status-btn ${status} ${mark?.status===status?'chosen':''}" data-mark="${s.id}" data-status="${status}" aria-pressed="${mark?.status===status}">${ico(markIcons[status])}${labels[status]}</button>`).join('')}
      ${mark?.status==='absent'?'<span class="status-label absent">舊缺席</span>':''}
      </div></td><td><button class="note-btn ${mark?.note?'has-note':''}" data-note="${s.id}" title="編輯備註" aria-label="編輯 ${esc(s.name)} 的備註">${ico('note')}</button></td></tr>`;
  }).join('') || `<tr><td colspan="5" class="empty">${state.students.length?'沒有符合搜尋的學生':'本時段沒有應點名學生'}</td></tr>`;
}
function renderSummary() {
  const c = counts(), total = state.students.length, done = total-c.pending;
  let start = 0;
  const colors = {present:'#28a47d',absent:'#df6a6a',leave:'#e3a03b',pending:'#d6dfeb'};
  const segments = Object.keys(c).map(k=>{const end=start+(total?c[k]/total*100:0);const s=`${colors[k]} ${start}% ${end}%`;start=end;return s;});
  document.querySelector('#summary').innerHTML = `<div class="summary-head">${ico('chart')}<h2>本次統計</h2></div>
    <div class="donut" style="background:${total?'conic-gradient('+segments.join(',')+')':'#e4eaf2'}"><div class="donut-center"><strong>${done}<span style="font-size:16px"> / ${total}</span></strong><span>已點名</span></div></div>
    <div class="legend">${Object.keys(c).filter(k=>k!=='absent'||c.absent>0).map(k=>`<div class="legend-row"><i class="dot ${k}"></i>${k==='absent'?'舊缺席':labels[k]}<strong>${c[k]} 人</strong></div>`).join('')}</div>
    <div class="summary-divider"></div><div class="legend-row">出席率<strong style="margin-left:auto">${done?Math.round(c.present/done*100):0}%</strong></div>
    <p class="subtitle" style="font-size:11px">以已點名人數為分母</p>
    <button class="btn btn-primary quick-save" data-action="save">${ico('save')}儲存點名</button>
    <button class="btn btn-outline quick-reload" data-action="reload">重新載入紀錄</button>`;
  document.querySelector('#saveHint').innerHTML = state.dirty ? '<strong>有尚未儲存的變更</strong>' :
    (state.sessions[state.slot]?.session ? '已儲存 · '+esc(new Date(state.sessions[state.slot].session.saved_at).toLocaleString('zh-TW')) : '尚未儲存本時段紀錄');
}
function updateMarks() { state.dirty = true; renderRows(); renderSummary(); }
async function saveAttendance() {
  const marks = [...state.marks].filter(([,m])=>m.status && m.status!=='pending').map(([student_id,m])=>({student_id,...m}));
  if (!marks.length) { toast('請先標記至少一位學生'); return; }
  const result = await api('/api/attendance',{classId:state.classId,day:state.day,slot:state.slot,marks,savedAt:state.sessions[state.slot]?.session?.saved_at || null});
  state.sessions[state.slot] = result; state.dirty = false;
  document.querySelector('#slots').innerHTML = slotCards(); renderSummary(); toast('點名紀錄已儲存');
}
function openModal(title, content, onSubmit, submitLabel='儲存') {
  document.querySelector('#modalContent').innerHTML = `<h2 class="modal-title">${title}</h2><form id="modalForm">${content}
    <div class="form-error" id="formError" role="alert"></div><div class="modal-actions"><button type="button" class="btn btn-outline" data-action="close-modal">取消</button>
    <button type="submit" class="btn btn-primary">${submitLabel}</button></div></form>`;
  document.querySelector('#modalForm').onsubmit = async e => {
    e.preventDefault();
    try { await onSubmit(new FormData(e.currentTarget)); modal.close(); }
    catch (err) { document.querySelector('#formError').textContent = err.message; }
  };
  modal.showModal();
}
function noteModal(id) {
  const s = state.students.find(s=>s.id===id), mark = state.marks.get(id);
  openModal(esc(s.name)+' · 備註',`<div class="form-grid"><label>備註內容<textarea class="control" name="note" maxlength="200" placeholder="例如：家長來電請假">${esc(mark?.note || '')}</textarea></label>
    ${!mark?.status ? '<label>點名狀態<select class="control" name="status" required><option value="">請先選擇</option><option value="present">出席</option><option value="leave">請假</option></select></label>' : ''}</div>`, f=>{
    const status = mark?.status || f.get('status');
    state.marks.set(id,{status,note:f.get('note')}); updateMarks();
  },'套用');
}
function renderRoster() {
  main.innerHTML = head('名冊管理','學生名冊','維護學生年級與座號，名單依年級、座號排序。',
    `<button class="btn btn-outline" data-action="new-class">${ico('plus')}新增班級</button>`) +
    `<div class="context-row">${classPicker()}<div class="inline-actions">
      <button class="btn btn-outline" data-action="import">${ico('list')}批次新增</button>
      <button class="btn btn-primary" data-action="new-student">${ico('plus')}新增學生</button></div></div>
    ${window.localAttendanceBackup ? '<div class="local-tools"><button class="btn btn-outline" data-action="backup">下載資料備份</button><button class="btn btn-outline" data-action="restore">還原備份</button><input id="restoreFile" type="file" accept=".json,application/json" hidden></div>' : ''}
      <section class="card"><div class="panel-head"><h2>學生名冊</h2><span class="count-pill" id="rosterCount"></span></div>
      <div class="table-wrap"><table><thead><tr><th>年級</th><th>座號</th><th>學生姓名</th><th>操作</th></tr></thead><tbody id="rosterList"></tbody></table></div></section>
      <div class="tip">${ico('info')}<div><strong>名冊說明</strong><p>移出名冊後，既有點名紀錄仍保留於統計報表。</p></div></div>`;
  document.querySelector('#rosterCount').textContent = `共 ${state.students.length} 人`;
  document.querySelector('#rosterList').innerHTML = state.students.map(s=>`<tr><td class="class-cell">${esc(gradeName(s))}</td><td class="seat">${esc(s.number)}</td><td class="student-name">${esc(s.name)}</td>
    <td><button class="btn btn-outline" data-edit="${s.id}">${ico('note')}編輯</button></td></tr>`).join('') || '<tr><td colspan="4" class="empty">尚無學生，請新增名冊。</td></tr>';
}
async function loadRoster() {
  state.students = await api('/api/roster?'+new URLSearchParams({classId:state.classId})); renderRoster();
}
function studentModal(id) {
  const s = state.students.find(s=>s.id===id);
  openModal(s?'編輯學生':'新增學生',`<div class="form-grid">
    <label>年級<select class="control" name="grade" required>${gradeOptions(s?.grade)}</select></label>
    <label>座號<input class="control" name="number" required maxlength="12" placeholder="例如：01" value="${esc(s?.number || '')}"></label>
    <label>姓名<input class="control" name="name" required maxlength="60" value="${esc(s?.name || '')}"></label>
    ${s?'<label style="display:flex;align-items:center"><input type="checkbox" name="archive"> 移出目前名冊（保留歷史紀錄）</label>':''}</div>`, async f=>{
    const student = {number:f.get('number'),name:f.get('name'),grade:Number(f.get('grade'))};
    if (s) await api('/api/student',{id:s.id,...student,archive:f.has('archive')});
    else await api('/api/roster',{classId:state.classId,students:[student]});
    await refreshClasses(); await loadRoster(); toast('名冊已更新');
  });
}
function importModal() {
  openModal('批次新增學生',`<div class="form-grid"><label>每行依序填寫年級、座號、姓名，以空格或逗號分隔
    <textarea class="control" name="entries" required placeholder="3 01 林小明&#10;4 02 陳小華"></textarea></label></div>`, async f=>{
    const students = String(f.get('entries')).trim().split(/\r?\n/).filter(l=>l.trim()).map(line=>{
      const [grade,number,...name] = line.trim().split(/[\s,，\t]+/); return {grade:Number(grade),number,name:name.join(' ')};
    });
    await api('/api/roster',{classId:state.classId,students}); await refreshClasses(); await loadRoster(); toast('學生已新增');
  },'新增名冊');
}
function newClassModal() {
  openModal('新增班級','<div class="form-grid"><label>班級名稱<input class="control" name="name" required maxlength="60" placeholder="例如：課後照顧 C 班"></label></div>',async f=>{
    const result = await api('/api/classes',{name:f.get('name')}); state.classId = result.id;
    await refreshClasses(); await loadRoster(); toast('班級已新增');
  },'新增班級');
}
function renderReports() {
  const c = {present:0,absent:0,leave:0}; state.reportRows.forEach(r=>c[r.status]++);
  const groups = new Map();
  state.reportRows.forEach(r=>{
    const key = JSON.stringify([r.day,r.class_name,r.slot]);
    if (!groups.has(key)) groups.set(key,{day:r.day,className:r.class_name,slot:r.slot,present:0,absent:0,leave:0});
    groups.get(key)[r.status]++;
  });
  main.innerHTML = head('行政統計','統計報表','依日期與班級查詢兩次點名紀錄，匯出 Excel 可開啟的 CSV。',`<button class="btn btn-primary" data-action="export" ${state.reportRows.length?'':'disabled'}>${ico('download')}匯出 CSV</button>`) +
    `<section class="card panel-filters">
      <div class="filter-stack"><label class="field-label" for="from">起始日期</label><input class="control" type="date" id="from" value="${state.reportFrom}"></div>
      <div class="filter-stack"><label class="field-label" for="to">結束日期</label><input class="control" type="date" id="to" value="${state.reportTo}"></div>
      <div class="filter-stack"><label class="field-label" for="reportClass">班級</label><select class="control" id="reportClass">${classOptions(state.reportClass,true)}</select></div>
      <button class="btn btn-primary" data-action="query">${ico('search')}查詢</button></section>
    <div class="metric-grid">${[['點名人次',state.reportRows.length],['出席',c.present],['缺席',c.absent],['請假',c.leave]].map(([l,n])=>
      `<div class="card metric"><span>${l}</span><strong>${n}</strong></div>`).join('')}</div>
    <section class="card" style="margin-bottom:18px"><div class="panel-head"><h2>班級時段統計</h2></div>
    <div class="table-wrap"><table><thead><tr><th>日期</th><th>班級</th><th>時段</th><th>出席</th><th>缺席</th><th>請假</th><th>合計</th></tr></thead><tbody>
    ${[...groups.values()].map(g=>`<tr><td>${esc(g.day)}</td><td>${esc(g.className)}</td><td>${esc(g.slot)}</td><td>${g.present}</td><td>${g.absent}</td><td>${g.leave}</td><td>${g.present+g.absent+g.leave}</td></tr>`).join('') || '<tr><td colspan="7" class="empty">此範圍尚無統計資料。</td></tr>'}
    </tbody></table></div></section>
    <section class="card"><div class="panel-head"><h2>點名明細</h2><span class="count-pill">共 ${state.reportRows.length} 筆</span></div>
    <div class="table-wrap"><table><thead><tr><th>日期</th><th>時段</th><th>課後班</th><th>年級</th><th>座號</th><th>姓名</th><th>狀態</th><th>備註</th></tr></thead><tbody>
    ${state.reportRows.map(r=>`<tr><td>${esc(r.day)}</td><td>${esc(r.slot)}</td><td>${esc(r.class_name)}</td><td>${esc(gradeName(r))}</td><td>${esc(r.number)}</td><td class="student-name">${esc(r.name)}</td>
      <td><span class="status-label ${r.status}">${labels[r.status]}</span></td><td>${esc(r.note)}</td></tr>`).join('') || '<tr><td colspan="8" class="empty">此查詢範圍尚無已儲存的點名紀錄。</td></tr>'}
    </tbody></table></div></section>`;
}
async function loadReports() {
  if (state.reportFrom > state.reportTo) throw new Error('起始日期不可晚於結束日期');
  state.reportRows = await api('/api/report?'+new URLSearchParams({from:state.reportFrom,to:state.reportTo,classId:state.reportClass}));
  renderReports();
}
function exportCSV() {
  const cells = [['日期','時段','課後班','年級','座號','姓名','狀態','備註'],...state.reportRows.map(r=>[r.day,r.slot,r.class_name,r.grade||'',r.number,r.name,labels[r.status],r.note])];
  const csv = '\ufeff'+cells.map(row=>row.map(v=>{
    let s = String(v ?? ''); if (/^[=+@\-\t\r]/.test(s)) s = "'"+s;
    return '"'+s.replace(/"/g,'""')+'"';
  }).join(',')).join('\r\n');
  const url = URL.createObjectURL(new Blob([csv],{type:'text/csv;charset=utf-8'}));
  const a = document.createElement('a'); a.href=url; a.download=`課後班點名_${state.reportFrom}_${state.reportTo}.csv`; a.click();
  setTimeout(()=>URL.revokeObjectURL(url),1000); toast('CSV 已匯出');
}
async function showPage(page) {
  state.dirty = false; state.page = page; navigation();
  if (page!=='attendance') delete document.body.dataset.theme;
  if (page==='attendance') { await loadAttendance(true); renderAttendance(); }
  if (page==='roster') await loadRoster();
  if (page==='reports') await loadReports();
}
document.querySelector('#schoolIcon').innerHTML = ico('school');
document.addEventListener('click', async e=>{
  const b = e.target.closest('button'); if (!b) return;
  try {
    if (b.dataset.nav) {
      if (b.dataset.nav===state.page || !canLeave()) return;
      return await showPage(b.dataset.nav);
    }
    if (b.dataset.slot) {
      if (b.dataset.slot===state.slot || !canLeave()) return;
      state.slot=b.dataset.slot; await loadAttendance(); return renderAttendance();
    }
    if (b.dataset.mark) {
      const id=Number(b.dataset.mark), previous=state.marks.get(id);
      state.marks.set(id,{status:b.dataset.status,note:previous?.note || ''}); return updateMarks();
    }
    if (b.dataset.note) return noteModal(Number(b.dataset.note));
    if (b.dataset.edit) return studentModal(Number(b.dataset.edit));
    switch (b.dataset.action) {
      case 'all-present':
        if (state.marks.size && !window.confirm('將所有學生標記為出席，保留原有備註？')) return;
        state.students.forEach(s=>state.marks.set(s.id,{status:'present',note:state.marks.get(s.id)?.note || ''}));
        return updateMarks();
      case 'save': return await saveAttendance();
      case 'reload':
        if (!canLeave()) return;
        await loadAttendance(); renderAttendance(); return toast('已載入最新紀錄');
      case 'close-modal': return modal.close();
      case 'new-class': return newClassModal();
      case 'new-student': return studentModal();
      case 'import': return importModal();
      case 'backup': return window.localAttendanceBackup?.download();
      case 'restore': return document.querySelector('#restoreFile')?.click();
      case 'query':
        state.reportFrom=document.querySelector('#from').value; state.reportTo=document.querySelector('#to').value;
        state.reportClass=Number(document.querySelector('#reportClass').value);
        if (!state.reportFrom || !state.reportTo) throw new Error('請選擇完整日期範圍');
        return await loadReports();
      case 'export': return exportCSV();
    }
  } catch (err) { toast(err.message); }
});
document.addEventListener('input',e=>{
  if (e.target.id==='search') { state.query=e.target.value; renderRows(); }
});
document.addEventListener('change',async e=>{
  try {
    if (e.target.id==='restoreFile' && e.target.files[0]) {
      const file=e.target.files[0];
      if (!window.confirm('還原會取代此瀏覽器現有資料。確定繼續？')) { e.target.value=''; return; }
      await window.localAttendanceBackup.restore(file);
      await refreshClasses(); await loadRoster(); toast('備份已還原'); return;
    }
    if (e.target.id==='classSelect') {
      const id=Number(e.target.value);
      if (state.page==='attendance' && !canLeave()) { e.target.value=state.classId; return; }
      state.classId=id;
      if (state.page==='attendance') { await loadAttendance(true); renderAttendance(); }
      else await loadRoster();
    }
    if (e.target.id==='daySelect') {
      const day=e.target.value;
      if (!day || !canLeave()) { e.target.value=state.day; return; }
      state.day=day; await loadAttendance(true); renderAttendance();
    }
  } catch (err) { toast(err.message); }
});
window.addEventListener('beforeunload',e=>{if(state.dirty){e.preventDefault();e.returnValue='';}});
(async()=>{try { await refreshClasses(); await showPage('attendance'); } catch(err) { main.innerHTML='<div class="card empty">無法載入資料，請確認系統已啟動後重新整理。</div>'; toast(err.message); }})();
