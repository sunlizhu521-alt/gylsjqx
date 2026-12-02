const fs = require('node:fs'), path = require('node:path'), {createHash} = require('node:crypto');
const root = path.resolve(__dirname,'..');
function runtimeFiles(base=root) {
  const files=[];
  for (const dir of ['.','beihuo']) for (const file of fs.readdirSync(path.join(base,dir))) {
    if (/\.(html|css|js)$/.test(file)) files.push(path.posix.join(dir,file));
  }
  function visit(dir) { for (const entry of fs.readdirSync(path.join(base,dir),{withFileTypes:true})) {
    const file=path.posix.join(dir,entry.name);
    if (entry.isDirectory()) visit(file); else if (entry.isFile()) files.push(file);
  } }
  visit('vendor');
  for (const file of ['internal-statement-template.xlsx','payment-template.docx','receipt-default-signature.png','quality-seal.png']) {
    if (fs.existsSync(path.join(base,'assets',file))) files.push('assets/'+file);
  }
  if (fs.existsSync(path.join(base,'.nojekyll'))) files.push('.nojekyll');
  return files.sort();
}
function buildSite(out=path.join(root,'dist'),base=root) {
  out=path.resolve(out); base=path.resolve(base);
  if (out===base || base.startsWith(out+path.sep)) throw Error('输出目录不能覆盖项目源码');
  const files=runtimeFiles(base), content=new Map(files.map(file=>[file,fs.readFileSync(path.join(base,file))]));
  const hash=createHash('sha256');for(const [name,bytes] of content)hash.update(name+'\0').update(bytes);
  const version=hash.digest('hex').slice(0,16);
  fs.rmSync(out,{recursive:true,force:true});fs.mkdirSync(out,{recursive:true});
  for(const [file,bytes] of content){
    let data=bytes;
    // Version local quoted script/style/module URLs, including dynamic loaders.
    // A content-derived build version also invalidates iframe HTML consistently.
    if (!file.startsWith('vendor/') && /\.(html|js|css)$/.test(file)) data=bytes.toString().replace(/(["'])([^"'\s<>]+\.(?:js|mjs|css))(?:\?[^"'\s<>]*)?\1/g,(match,quote,url)=>{
      if (/^(?:[a-z]+:|\/\/|\/)/i.test(url)) return match;
      const target=path.posix.normalize(path.posix.join(path.posix.dirname(file),url));
      return content.has(target)?`${quote}${url}?v=${version}${quote}`:match;
    });
    const target=path.join(out,file);fs.mkdirSync(path.dirname(target),{recursive:true});fs.writeFileSync(target,data);
  }
  const manifest={version,files:Object.fromEntries(files.map(file=>[file,createHash('sha256').update(fs.readFileSync(path.join(out,file))).digest('hex')]))};
  fs.writeFileSync(path.join(out,'build-manifest.json'),JSON.stringify(manifest,null,2)+'\n');
  return manifest;
}
if(require.main===module){const result=buildSite();console.log(`Built ${Object.keys(result.files).length} runtime files; version ${result.version}`);}
module.exports={runtimeFiles,buildSite};
