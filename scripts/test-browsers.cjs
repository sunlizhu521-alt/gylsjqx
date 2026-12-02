// Optional full browser suite. Requires an existing Playwright environment and HTTP server.
const fs=require('node:fs'),path=require('node:path'),{spawnSync}=require('node:child_process');
const root=path.resolve(__dirname,'..');
const files=['tests','beihuo/tests'].flatMap(dir=>fs.readdirSync(path.join(root,dir)).filter(f=>f.endsWith('-browser.cjs')).map(f=>path.join(dir,f))).sort();
for(const file of files){
  console.log(`Running ${file}`);
  const result=spawnSync(process.execPath,[file],{cwd:root,env:process.env,stdio:'inherit'});
  if(result.error)throw result.error;
  if(result.status!==0)process.exit(result.status||1);
}
