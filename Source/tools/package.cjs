// 在独立构建目录组装，不向成品复制 node_modules、测试文档或业务工程。
const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");
const JSZip = require("../web/node_modules/jszip");
const root = path.resolve(__dirname, "..");

const source = name => path.join(root, name);
const sdk = "packages/onlyoffice/9.4.0-ce";
const digest = name => crypto.createHash("sha256").update(fs.readFileSync(name)).digest("hex");
function files(dir) {
  return fs.readdirSync(dir, { recursive: true }).filter(name => fs.statSync(path.join(dir,name)).isFile())
    .map(name => name.replaceAll("\\","/")).sort();
}

async function pack() {
  const out = path.resolve(process.argv[2]);
  if (fs.existsSync(out)) throw Error("输出目录已存在，请使用新目录。");
  if (digest("sdk/LICENSE.txt") !== digest(source("licenses/ONLYOFFICE.txt"))) throw Error("编辑器许可与发行包不一致");
  fs.cpSync(source("dist"), out, {recursive:true});
  fs.copyFileSync("sdk/LICENSE.txt", path.join(out, "LICENSE.txt"));
  fs.writeFileSync(path.join(out, "THIRD-PARTY-NOTICES.txt"), require("./notices.cjs")(process.argv[3]));
  for (const name of files("sdk")) {
    if (name.endsWith(".d.ts")) continue;
    if (/^(core-fonts\/|sdkjs\/(visio|pdf)\/|sdkjs\/slide\/themes\/src\/|web-apps\/apps\/(pdfeditor|visioeditor)\/)/.test(name)) continue;
    if (/\/(mobile|resources\/help|api\/wopi)\//.test(name)) continue;
    const target = path.join(out,sdk,name);
    fs.mkdirSync(path.dirname(target),{recursive:true});
    fs.copyFileSync(path.join("sdk",name),target);
  }

  // 适配源码单独交付，运行目录只含成品和许可信息。
  const zip = new JSZip();
  const add = (name,file) => zip.file(name, fs.readFileSync(file), {date:new Date(2026,11,22),createFolders:false});
  for (const name of [".gitignore","README.md","README.zh-CN.md","docs/images/workspace.png","docs/examples/weekly-review.xlsx",
      "preview/README.md","preview/THIRD-PARTY-NOTICES.txt","preview/OfficePreview.csproj","preview/app.manifest",
      "preview/Program.cs","preview/PreviewWindow.cs","preview/DocumentWatch.cs","preview/DocumentServiceClient.cs",
      "LICENSE","build.ps1","PROTOCOL.md","global.json","web/index.html","web/package-lock.json","web/package.json",
      "web/tsconfig.json","host/Program.cs","host/OfficeHost.csproj","host/DownloadFileHelper.cs"])
    add(name,source(name));
  for (const dir of ["web/src","vendor","licenses","tools"]) {
    for (const name of files(source(dir))) {
      if (/\.(ts|js|css|txt|cjs|ps1)$|(^|\/)LICENSE$/.test(name)) add(dir+"/"+name,source(dir+"/"+name));
    }
  }
  for (const name of files(source("host/src"))) {
    if (name.endsWith(".cs")) add("host/src/"+name,source("host/src/"+name));
  }
  // 可选的 Rust 服务只收录构建输入，排除本机 target 目录。
  for (const name of [".gitignore","README.md","preview.ps1","Cargo.toml","Cargo.lock"])
    add("host-rust/"+name,source("host-rust/"+name));
  for (const dir of ["host-rust/src","host-rust/resources"]) {
    for (const name of files(source(dir))) {
      if (/\.(rs|html|css|json)$/.test(name)) add(dir+"/"+name,source(dir+"/"+name));
    }
  }
  add("third-party/exceljs.min.js.map",source("web/node_modules/exceljs/dist/exceljs.min.js.map"));
  fs.writeFileSync(out+"-source.zip",await zip.generateAsync({type:"nodebuffer",compression:"DEFLATE"}),{flag:"wx"});
  // 对照提取后的原始文件验证关键 SDK 资源，校验资料不放入运行目录。
  const hashes = Object.fromEntries(files(out).map(name => [name, digest(path.join(out,name))]));
  const sdkFiles = JSON.parse(fs.readFileSync("sdk-files.json","utf8"));
  for (const [file, expected] of Object.entries(sdkFiles.sha256)) {
    if (hashes[sdk + "/" + file.slice(4)] !== expected) throw Error("静态资源校验失败 " + file);
  }
  fs.writeFileSync(out+"-build.json", JSON.stringify(hashes,null,2)+"\n");
}
pack().catch(error=>{console.error(error);process.exitCode=1});
