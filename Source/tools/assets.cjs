// 只处理通过校验的社区版资源，独立生成最小字体目录及本地配置。
const fs=require('node:fs'), path=require('node:path'), crypto=require('node:crypto');
// 当前目录为独立的构建暂存目录。
const read=f=>fs.readFileSync(f);
const sha=f=>crypto.createHash('sha256').update(read(f)).digest('hex');
const prefix='sdk/web-apps/apps/api/documents/api.js';

// 模板本身支持未设哈希前缀的静态目录，原样提供。
fs.writeFileSync(prefix,read(prefix+'.tpl'));
// 只裁掉未随包部署的 Visio 预加载链接，保留原声明和三种编辑器的预热。
const preload='sdk/web-apps/apps/api/documents/preload.html';
const original=read(preload).toString();
const cleaned=original.replace(/^[ \t]*<link rel="preload"[^>]+\/(?:visio|visioeditor)\/[^>]+>\r?\n/gm,'');
if (original===cleaned || cleaned.includes('visioeditor/')) throw Error('社区版预加载文件结构已改变');
fs.writeFileSync(preload,cleaned.replace('<head>', '<head>\n    <!-- WarrenQ-F1 2026-12-22：移除未部署的 Visio 预加载链接。 -->'));
fs.writeFileSync('sdk/themes.json','{"themes":[]}');
fs.writeFileSync('sdk/plugins.json','{"pluginsData":[]}');
// 不分发需另行转换的原始 PPT 模板。仍可使用文档中嵌入的主题。
fs.mkdirSync('sdk/sdkjs/slide/themes',{recursive:true});
fs.writeFileSync('sdk/sdkjs/slide/themes/themes.js','window.AscCommon["g_defaultThemes"] = [];\n');
const families=[
 ['Carlito','crosextra/Carlito-@.ttf'],
 ['Droid Sans Fallback','droid/DroidSansFallbackFull.ttf'],
 ['Liberation Mono','liberation/LiberationMono-@.ttf'],
 ['Liberation Sans','liberation/LiberationSans-@.ttf'],
 ['Liberation Serif','liberation/LiberationSerif-@.ttf']
];
const files=[],infos=[],sources={},metrics=[];
// 从社区版自带字体的 OS/2 表生成字体匹配数据，不导入原工程的字体或 AllFonts.js。
function i32(n){const b=Buffer.alloc(4);b.writeUInt32LE(n>>>0);return b}
function i16(n){const b=Buffer.alloc(2);b.writeInt16LE(n<<16>>16);return b}
function label(s){const b=Buffer.from(s);return Buffer.concat([i32(b.length),b])}
function describe(data,name,file,style){
 const tables={};
 for(let i=0;i<data.readUInt16BE(4);i++){
  const start=12+16*i;
  const offset=data.readUInt32BE(start+8);
  tables[data.toString('ascii',start,start+4)]=data.subarray(offset,offset+data.readUInt32BE(start+12));
 }
 const os=tables['OS/2'],em=tables.head.readUInt16BE(18);
 const measure=p=>i16(os.length<p+2?0:Math.round(1000*os.readInt16BE(p)/em));
 const record=Buffer.concat([label(name),i32(0),label(file),i32(0),i32(+style.includes('Italic')),i32(+style.includes('Bold')),i32(+name.includes('Mono')),i32(10),os.subarray(32,42),
 ...[42,46,50,54,78,82].map(pos=>i32(os.length<pos+4?0:os.readUInt32BE(pos))),
 i16(os.readUInt16BE(4)),i16(os.readUInt16BE(6)),i16(os.readUInt16BE(30)),i16(1),
 ...[2,68,70,72,86,88].map(measure),i16(os.readUInt16BE(8))]);
 return Buffer.concat([i32(4+record.length),record]);
}
fs.mkdirSync('sdk/fonts',{recursive:true});
for(const [name,pattern] of families){
 const row=[name];
 for(const style of ['Regular','Italic','Bold','BoldItalic']){
  if(style!=='Regular'&&!pattern.includes('@')){row.push(-1,-1);continue}
  const file=pattern.replace('@',style), id=String(files.length).padStart(3,'0');
  const source='sdk/core-fonts/'+file;
  const data=read(source);
  if (/^(Carlito|LiberationSans|DroidSans)/.test(path.basename(file))) {
   fs.mkdirSync('sdk/x2t-fonts',{recursive:true});
   fs.copyFileSync(source, 'sdk/x2t-fonts/'+path.basename(file));
  }
  metrics.push(describe(data,name,file,style));
  // 转成浏览器字体目录使用的传输格式。
  const header=[160,102,214,32,20,150,71,250,149,105,184,80,176,65,73,72];
  for(let i=0;i<32;i++)data[i]^=header[i%header.length];
  fs.writeFileSync('sdk/fonts/'+id,data);
  sources[id]=file;
  row.push(files.length,0);files.push(id);
 }
 infos.push(row);
}
const catalog=Buffer.concat([i32(metrics.length),...metrics]).toString('base64');
const model={__all_fonts_js_version__:2,__fonts_files:files,__fonts_infos:infos,__fonts_ranges:[0,11903,3,11904,65535,1],g_fonts_selection_bin:catalog};
fs.writeFileSync('sdk/sdkjs/common/AllFonts.js',Object.entries(model).map(([key,val])=>'window['+JSON.stringify(key)+']='+JSON.stringify(val)+';').join('\n'));
const checks=['sdk/x2t/x2t.js','sdk/x2t/x2t.wasm',prefix+'.tpl',prefix,'sdk/sdkjs/common/AllFonts.js'];
for(const family of ['word','cell','slide']) for(const filename of ['sdk-all-min.js','sdk-all.js','sdk-all.bin'])checks.push('sdk/sdkjs/'+family+'/'+filename);
for(const family of ['documenteditor','spreadsheeteditor','presentationeditor']) for(const filename of ['index.html','app.js'])checks.push('sdk/web-apps/apps/'+family+'/main/'+filename);
fs.writeFileSync('sdk-files.json',JSON.stringify({sha256:Object.fromEntries(checks.map(f=>[f,sha(f)])),fonts:sources},null,2));
fs.copyFileSync('sdk/sdkjs/common/serviceworker/document_editor_service_worker.js','sdk/document_editor_service_worker.js');
console.log('离线字体文件数', files.length);

