const fs = require('node:fs');
const path = require('node:path');
const root = path.resolve(__dirname,'..');
const dest = path.join(root,'docs');
fs.mkdirSync(dest,{recursive:true});
const html = fs.readFileSync(path.join(root,'public','index.html'),'utf8')
  .replace('href="/style.css"','href="./style.css"')
  .replace('<script src="/app.js"></script>','<script src="./local-adapter.js"></script>\n  <script src="./app.js"></script>');
fs.writeFileSync(path.join(dest,'index.html'),html);
for (const name of ['app.js','style.css']) fs.copyFileSync(path.join(root,'public',name),path.join(dest,name));
fs.copyFileSync(path.join(__dirname,'local-adapter.js'),path.join(dest,'local-adapter.js'));
fs.writeFileSync(path.join(dest,'.nojekyll'),'');
console.log('GitHub Pages 網頁版已產生於 docs/');
