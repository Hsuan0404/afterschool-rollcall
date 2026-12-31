const fs=require('node:fs');
const path=require('node:path');
const root=path.resolve(__dirname,'..');
const read=name=>fs.readFileSync(path.join(root,'public',name),'utf8');
const css=read('style.css'), app=read('app.js');
const logo='data:image/png;base64,'+fs.readFileSync(path.join(root,'public','school-logo.png')).toString('base64');
const bridge=`
window.gasAttendanceApi = (path, data) => new Promise((resolve, reject) => {
  google.script.run
    .withSuccessHandler(resolve)
    .withFailureHandler(error => reject(new Error(error.message || '雲端操作失敗')))
    .attendanceApi(path, data === undefined ? null : data);
});`;
const html=read('index.html')
  .replace('/school-logo.png',logo)
  .replace('<link rel="stylesheet" href="/style.css">','<style>\n'+css+'\n</style>')
  .replace('<main id="main">','<div class="local-banner">雲端版 · 點名資料儲存至 Google 試算表，重新載入可查看最新紀錄。</div>\n      <main id="main">')
  .replace('<script src="/app.js"></script>','<script>\n'+bridge+'\n'+app+'\n</script>');
fs.mkdirSync(path.join(root,'gas'),{recursive:true});
fs.writeFileSync(path.join(root,'gas','Index.html'),html);
console.log('GAS 網頁已產生於 gas/Index.html');
