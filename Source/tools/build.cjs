// 生成离线前端并校验社区版入口。
const fs=require('node:fs'), path=require('node:path');
const {pathToFileURL}=require('node:url');
const root=path.resolve(__dirname,'..');
process.chdir(root);
const modules=path.resolve('web/node_modules');
const vendor='vendor/WarrenQ.Office.Web';
const read=f=>fs.readFileSync(f,'utf8');
async function build(){
 const {build}=await import(pathToFileURL(path.join(modules,'vite/dist/node/index.js')).href);
 await build({configFile:false,root:path.resolve('web'),base:'./',resolve:{alias:{
  'WarrenQ.Office.Web':path.resolve(vendor,'index.ts'),
  'exceljs/dist/exceljs.min':path.join(modules,'exceljs/dist/exceljs.min.js')}},
  worker:{format:'es'},plugins:[{name:'resolve-bin',resolveId(id,imp){if(id.endsWith('.bin')&&imp)return path.resolve(path.dirname(imp),id+'.ts')}}],
  build:{target:'es2020',outDir:path.resolve('dist'),emptyOutDir:true}});
 const built=fs.readdirSync('dist/assets').filter(f=>f.endsWith('.js')).map(f=>read('dist/assets/'+f)).join('\n');
 if(!built.includes("9.4.0-ce") || built.includes("createConnector") ||
    ["advancedApi","branding","customization"].some(key => !built.includes(key+":!1") || built.includes(key+":!0")))
    throw Error("社区版入口或功能配置与预期不符");
}
build().catch(e=>{console.error(e);process.exitCode=1});
