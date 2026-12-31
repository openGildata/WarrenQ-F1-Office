// ONLYOFFICE 首次打开“关于”时才填充内容，只观察当前文档的面板。
export function setupAbout(doc: Document | null | undefined) {
  const panel = doc?.getElementById("about-menu-panel");
  if (!panel) return;

  function attach() {
    const company = panel.querySelector("#id-about-licensor-info");
    if (!company) return;
    observer.disconnect();
    if (panel.querySelector("#warrenq-about")) return;

    const section = doc.createElement("section");
    section.id = "warrenq-about";
    section.style.cssText = "margin:16px auto;max-width:720px;text-align:center;font-size:14px;line-height:1.6";
    section.innerHTML = `
      <strong>WarrenQ-F1 文档组件</strong>
      <p>2026-12-22 基于 Ascensio System SIA 的 ONLYOFFICE 社区版修改。原作 © 2009–2026 Ascensio System SIA。<br>
      本组件不提供担保。可按 GNU AGPL 第 3 版和适用附加条款修改及再分发。</p>
      <details>
        <summary style="cursor:pointer;text-decoration:underline">许可、修改记录及源码信息</summary>
        <label>查看内容 <select style="margin:8px 0;max-width:90%">
          <option>修改记录与署名</option>
          <option>许可全文</option>
          <option>源码获取</option>
          <option>第三方声明</option>
        </select></label>
        <pre tabindex="0" aria-label="文件正文" style="white-space:pre-wrap;overflow-wrap:anywhere;overflow:auto;max-height:24vh;text-align:left;font-size:13px;line-height:1.6;user-select:text"></pre>
      </details>`;
    company.after(section);
    setupNotices(section.querySelector("details")!);
  }

  const observer = new MutationObserver(attach);
  observer.observe(panel, { childList: true, subtree: true });
  attach();
}

// 只读取两份随包文件。切换内容时复用已加载的文本，失败后可重新展开重试。
function setupNotices(details: HTMLDetailsElement) {
  const select = details.querySelector("select")!;
  const text = details.querySelector("pre")!;
  const sections = new Map<string, string>();
  let loading = false;

  async function show() {
    if (loading || !details.open) return;
    const key = select.value;
    const file = key === "许可全文" ? "LICENSE.txt" : "THIRD-PARTY-NOTICES.txt";
    loading = select.disabled = true;
    try {
      if (!sections.has(key)) {
        text.textContent = "正在读取…";
        const result = await fetch("./" + file);
        if (!result.ok) throw new Error();
        const body = await result.text();
        if (key === "许可全文") sections.set(key, body);
        else {
          const parts = body.split(/^===== (修改记录与署名|源码获取|第三方声明) =====\r?$/m);
          for (let i = 1; i < parts.length; i += 2) sections.set(parts[i], parts[i + 1].trim());
        }
      }
      text.textContent = sections.get(key) || "请在 Office 目录查看 " + file;
    } catch {
      text.textContent = "无法读取 " + file + "，请重新展开或查看 Office 目录。";
    } finally {
      text.scrollTop = 0;
      loading = select.disabled = false;
    }
  }

  select.onchange = show;
  details.addEventListener("toggle", show);
}
