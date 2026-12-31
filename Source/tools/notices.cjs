// 源码仓库保留每份原文。运行包只提供完整的原厂许可和合并声明。
const fs = require("node:fs");
const path = require("node:path");

function notices(sourceUrl = "") {
  const folder = path.resolve(__dirname, "../licenses");
  const read = name => fs.readFileSync(path.join(folder, name), "utf8");
  const others = fs.readdirSync(folder).filter(name =>
    name.endsWith(".txt") && !["NOTICE.txt", "SOURCES.txt", "ONLYOFFICE.txt"].includes(name)
  ).sort();
  let source = read("SOURCES.txt");
  if (sourceUrl) {
    const url = new URL(sourceUrl);
    if (url.protocol !== "https:" || url.username || url.password || /[\r\n]/.test(sourceUrl))
      throw Error("源码地址应为不含登录信息的公开 HTTPS 地址。");
    source = "同版本源码下载地址（复制到浏览器打开）\n" + url.href + "\n\n" + source;
  }
  const sections = [
    ["修改记录与署名", read("NOTICE.txt")],
    ["源码获取", source],
    ["第三方声明", others.map(name => "----- " + name + " -----\n\n" + read(name)).join("\n\n")]
  ];
  return sections.map(([title, body]) => "===== " + title + " =====\n\n" + body).join("\n\n");
}

module.exports = notices;
