// 对构建、增量更新或发布后的目录做逐文件核验，拒绝遗留编辑器与缺少的许可文件。
const fs = require("node:fs"), path = require("node:path"), crypto = require("node:crypto");
const assert = require("node:assert/strict");
const root = path.resolve(process.argv[2]);
const manifest = process.argv[4] ? path.resolve(process.argv[4]) : root+"-build.json";
process.chdir(root);
const files = new Set();
// 构建清单只供组装、打包和复核使用，独立运行不依赖它。
const hashes = JSON.parse(fs.readFileSync(manifest,"utf8"));
for (const [name, hash] of Object.entries(hashes)) {
  assert(!name.includes("..") && !path.isAbsolute(name) && !name.includes("\\"),name);
  assert.equal(crypto.createHash("sha256").update(fs.readFileSync(name)).digest("hex"),hash,name);
  files.add(name);
}
// 桌面归档保留各平台候选。实际安装目录只接受本平台的一套宿主。
const hosts=fs.readdirSync("host").sort();
assert(hosts.length,"缺少文档服务");
if(process.argv[3]) assert.deepEqual(hosts,process.argv[3].split(",").sort(),"平台清单不匹配");
for(const rid of hosts){
  assert(/^(win-x64|(linux|osx)-(x64|arm64))$/.test(rid),rid);
  const dir="host/"+rid+"/", name=rid==="win-x64"?"WarrenQ.Office.Host.exe":"WarrenQ.Office.Host";
  const data=fs.readFileSync(dir+name);
  const arm=rid.endsWith("arm64");
  if(rid.startsWith("win-")){
    assert.equal(data.readUInt16LE(0),0x5a4d);
    const pe=data.readUInt32LE(60);
    assert.equal(data.readUInt32LE(pe),0x4550);
    assert.equal(data.readUInt16LE(pe+4),0x8664);
  } else if(rid.startsWith("linux-")){
    assert.equal(data.readUInt32BE(0),0x7f454c46);
    assert.equal(data[4],2);
    assert.equal(data.readUInt16LE(18),arm?183:62);
    const versions=[...new Set(data.toString("latin1").match(/GLIBC_\d+\.\d+(?:\.\d+)?/g))];
    assert(versions.length && versions.every(v=>/^GLIBC_2\./.test(v)&&parseInt(v.split(".")[1])<=28),"glibc 基线需复查");
  } else {
    assert.equal(data.readUInt32LE(0),0xfeedfacf);
    assert.equal(data.readUInt32LE(4),arm?0x0100000c:0x01000007);
    assert.equal(data.readUInt32LE(12),2);
  }
  if(process.platform!=="win32" && process.argv[3]===rid) fs.accessSync(dir+name,fs.constants.X_OK);
  files.add(dir+name);
}
for (const f of fs.readdirSync(".",{recursive:true})) {
  if (fs.statSync(f).isFile()) assert(files.has(f.replaceAll("\\","/")), "发现未登记文件 "+f);
}
for(const file of files) assert(!/\.(?:zip|d\.ts|map|cjs|ps1|cs|csproj)$/i.test(file),"运行包混入开发文件 "+file);
assert(!fs.readFileSync("index.html","utf8").includes("office-source.zip"));
const sdk = "packages/onlyoffice/9.4.0-ce/";
assert.deepEqual(fs.readdirSync("packages/onlyoffice").sort(),["9.4.0-ce"]);
for (const n of ["index.html","LICENSE.txt","THIRD-PARTY-NOTICES.txt",
  sdk+"web-apps/apps/api/documents/preload.html",
  ...["documenteditor","spreadsheeteditor","presentationeditor"].map(app=>sdk+"web-apps/apps/"+app+"/main/index.html"),
  sdk+"web-apps/apps/common/main/resources/img/header/dark-logo_s.svg",sdk+"sdkjs/common/AllFonts.js",sdk+"x2t/x2t.wasm"])
  assert(files.has(n),n);
assert(!fs.existsSync("legal"),"旧版声明目录未移除");
assert(fs.readFileSync("LICENSE.txt").equals(fs.readFileSync(path.join(__dirname,"../licenses/ONLYOFFICE.txt"))));
const notices = fs.readFileSync("THIRD-PARTY-NOTICES.txt","utf8");
const url = notices.match(/^同版本源码下载地址（复制到浏览器打开）\n(https:\/\/[^\r\n]+)/m)?.[1];
assert(notices === require("./notices.cjs")(url),"第三方声明或源码说明不完整");
console.log("社区版资源、许可和本地服务校验通过",hosts.join(", "),"文件总数",files.size);
