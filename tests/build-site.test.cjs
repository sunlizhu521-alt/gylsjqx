const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {createHash}=require('node:crypto'),{buildSite}=require('../scripts/build-site.cjs');
test('部署仅含运行文件，旧工具和测试不发布，依赖及版本可核验',()=>{
  const tmp=fs.mkdtempSync(path.join(os.tmpdir(),'gyl-site-'));
  try{
    const manifest=buildSite(path.join(tmp,'dist'));
    assert(!Object.keys(manifest.files).some(f=>/^(tests|scripts|beihuo\/(tests|vendor))\/|^(?:table-compare|stock-ship|shipping-forecast)[.-]|funds-budget-summary|shared-library|^README\.md$/.test(f)));
    for(const name of ['assets/internal-statement-template.xlsx','assets/payment-template.docx','assets/quality-seal.png','vendor/pdf.min.mjs','kingdee-purchase.html'])assert(manifest.files[name],name);
    for(const [name,hash] of Object.entries(manifest.files))assert.equal(createHash('sha256').update(fs.readFileSync(path.join(tmp,'dist',name))).digest('hex'),hash);
    for(const file of Object.keys(manifest.files).filter(f=>/\.html$/.test(f))){
      const text=fs.readFileSync(path.join(tmp,'dist',file),'utf8');
      for(const [,url] of text.matchAll(/(?:src|href)=["']([^"']+\.(?:js|css)(?:\?[^"']*)?)["']/g)){
        if(/^https?:/.test(url))continue;
        const [name,query]=url.split('?');assert.equal(query,'v='+manifest.version,file+' '+url);
        assert(manifest.files[path.posix.normalize(path.posix.join(path.posix.dirname(file),name))],file+' '+url);
      }
    }
    const app=fs.readFileSync(path.join(tmp,'dist/app-merge19.js'),'utf8');
    assert(app.includes(`'payment-tool.js?v=${manifest.version}'`));
    assert.equal(buildSite(path.join(tmp,'second')).version,manifest.version,'相同内容版本稳定');
  }finally{fs.rmSync(tmp,{recursive:true,force:true});}
});
test('运行文件内容变化会更新版本，文档变化不会；不能输出到源码根目录',()=>{
  const tmp=fs.mkdtempSync(path.join(os.tmpdir(),'gyl-version-')),src=path.join(tmp,'src');
  try{
    for(const dir of ['vendor','assets','beihuo'])fs.mkdirSync(path.join(src,dir),{recursive:true});
    fs.writeFileSync(path.join(src,'index.html'),'<script src="main.js?v=old"></script>');fs.writeFileSync(path.join(src,'main.js'),'const value=1;');
    const a=buildSite(path.join(tmp,'a'),src);
    fs.writeFileSync(path.join(src,'README.md'),'说明改变');
    fs.writeFileSync(path.join(src,'assets','private.xlsx'),'未批准的本地业务文件');
    const b=buildSite(path.join(tmp,'b'),src);assert.equal(b.version,a.version);assert(!b.files['assets/private.xlsx']);
    fs.writeFileSync(path.join(src,'main.js'),'const value=2;');assert.notEqual(buildSite(path.join(tmp,'c'),src).version,a.version);
    assert.throws(()=>buildSite(src,src),/覆盖/);
  }finally{fs.rmSync(tmp,{recursive:true,force:true});}
});
