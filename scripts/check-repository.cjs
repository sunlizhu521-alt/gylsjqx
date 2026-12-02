const fs = require('node:fs'), path = require('node:path'), {execFileSync} = require('node:child_process');
const root = path.resolve(__dirname,'..');
const tracked = execFileSync('git',['ls-files','-z'],{cwd:root,encoding:'utf8'}).split('\0').filter(Boolean);
const allowed = new Set(['assets/internal-statement-template.xlsx']);
const forbidden = tracked.filter(file => !allowed.has(file) && (/\.(xlsx|xls|xlsm|csv)$/i.test(file) || /(?:^|\/)\.env(?:\.|$)/.test(file)));
if (forbidden.length) throw Error('发现未授权发布的业务表或环境配置：\n'+forbidden.join('\n'));
let count=0;
for (const dir of ['.','beihuo','scripts']) for (const file of fs.readdirSync(path.join(root,dir))) {
  if (!/\.(js|cjs)$/.test(file)) continue;
  execFileSync(process.execPath,['--check',path.join(root,dir,file)],{stdio:'pipe'}); count++;
}
console.log(`PASS ${count} 个运行及构建脚本语法检查；业务文件发布边界检查通过。`);
