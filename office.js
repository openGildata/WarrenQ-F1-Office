'use strict';
const $ = selector => document.querySelector(selector);
const $$ = selector => [...document.querySelectorAll(selector)];
const media = matchMedia('(prefers-reduced-motion: reduce)');
const nav = $('#nav');
const menu = $('.hamburger');
const fields = $$('[data-en]');
const zh = fields.map(el => el.textContent);
let english = false;
const say = (cn,en) => english ? en : cn;

function setNav(open) {
  menu.setAttribute('aria-expanded', String(open));
  nav.classList.toggle('shown', open);
}
menu.addEventListener('click', () => setNav(!nav.classList.contains('shown')));
document.addEventListener('click', event => {
  if (!menu.contains(event.target)) setNav(false);
});
document.addEventListener('keydown', event => {
  if (event.key === 'Escape' && nav.classList.contains('shown')) { setNav(false); menu.focus(); }
});
$('header').addEventListener('focusout', event => {
  if (event.relatedTarget && !$('header').contains(event.relatedTarget)) setNav(false);
});
matchMedia('(max-width: 880px)').addEventListener('change', () => setNav(false));
function currentAnchor() {
  $$('#nav a').forEach(link => {
    if (link.hash === location.hash) link.setAttribute('aria-current','location');
    else link.removeAttribute('aria-current');
  });
}
addEventListener('hashchange', currentAnchor);
currentAnchor();

const storageKey = 'warrenq-f1-office.language';
const languageLinks = $$('[data-lang]');
const localAssets = ['src', 'href', 'alt'].flatMap(attr =>
  $$('[data-en-' + attr + ']').map(el => ({el, attr, zh: el.getAttribute(attr), en: el.getAttribute('data-en-' + attr)})));
function initialLanguage() {
  const requested = new URLSearchParams(location.search).get('lang')?.toLowerCase();
  if (requested === 'en' || requested === 'zh') return requested;
  // 浏览器禁止本地存储时，语言链接仍可独立工作。
  try {
    const saved = localStorage.getItem(storageKey);
    if (saved === 'en' || saved === 'zh') return saved;
  } catch {}
  return /^en\b/i.test(navigator.language) ? 'en' : 'zh';
}
function updateLanguageLinks() {
  for (const link of languageLinks) {
    const url = new URL(location.href);
    url.searchParams.set('lang', link.dataset.lang);
    link.href = url.href;
  }
}
function setLanguage(lang) {
  english = lang === 'en';
  document.documentElement.lang = say('zh-CN','en');
  document.title = 'WarrenQ-F1 Office · ' + say('开源桌面文档组件', 'Open-source desktop document editing');
  $('meta[name=description]').content = say(
    'WarrenQ-F1 Office 是基于 ONLYOFFICE 社区版的开源桌面文档组件，可在应用内打开、编辑和保存 DOCX、XLSX、PPTX。',
    'Embed ONLYOFFICE Community Edition in your desktop app to open, edit and save DOCX, XLSX and PPTX files locally.');
  fields.forEach((el, i) => el.textContent = english ? el.dataset.en : zh[i]);
  for (const {el,attr,zh,en} of localAssets) {
    const value = say(zh,en);
    if (el.getAttribute(attr) !== value) el.setAttribute(attr,value);
  }
  languageLinks.forEach(link => {
    if (link.dataset.lang === lang) link.setAttribute('aria-current', 'true');
    else link.removeAttribute('aria-current');
  });
  $('.lang').setAttribute('aria-label',say('语言','Language'));
  menu.setAttribute('aria-label',say('菜单','Menu'));
  nav.setAttribute('aria-label',say('页面导航','Site navigation'));
  $('#plus').setAttribute('aria-label',say('加一','Increase by one'));
  $('#minus').setAttribute('aria-label',say('减一','Decrease by one'));
  $('.h6').setAttribute('aria-label',say('编辑 H6','Edit H6'));
  $('#copy-status').textContent = '';
  updateLanguageLinks();
}
languageLinks.forEach(link => link.addEventListener('click', event => {
  if (event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;
  event.preventDefault();
  const lang = link.dataset.lang;
  try { localStorage.setItem(storageKey, lang); } catch {}
  try { history.replaceState(null, '', link.href); } catch { /* 本地文件可能禁止修改地址。 */ }
  setLanguage(lang);
}));
addEventListener('hashchange', updateLanguageLinks);
addEventListener('popstate', () => setLanguage(initialLanguage()));
setLanguage(initialLanguage());

const tabs = $$('.format-tabs [role=tab]');
function showEditor(selected) {
  for (const tab of tabs) {
    const active = tab === selected;
    tab.setAttribute('aria-selected', String(active));
    tab.tabIndex = active ? 0 : -1;
    document.getElementById(tab.getAttribute('aria-controls')).hidden = !active;
  }
}
tabs.forEach((tab, index) => {
  tab.addEventListener('click', () => showEditor(tab));
  tab.addEventListener('keydown', event => {
    const target = {ArrowRight:index+1, ArrowLeft:index-1, Home:0, End:tabs.length-1}[event.key];
    if (target === undefined) return;
    event.preventDefault();
    const next = tabs[(target + tabs.length) % tabs.length];
    showEditor(next);
    next.focus();
  });
});
// 对应 weekly-review.xlsx 的 H6、当行公式和第 16 行汇总，其他格取原始周报的固定值。
const number = $('#number');
const percent = value => (value * 100).toFixed(1) + '%';
let count = 4;
function render(value) {
  const prev = count;
  count = Math.max(0, Math.min(99, value));
  const done = 16 + count;
  const left = Math.max(20 - done, 0);
  const total = 135 + done;
  const cells = { h6: count, i6: done, j6: left, k6: percent(done/20),
    h16: 23+count, i16: total, j16: 20+left, k16: percent(total/175) };
  $$('[data-cell]').forEach(cell => cell.textContent = cells[cell.dataset.cell]);
  $('#sum').textContent = total;
  if (prev !== count && !media.matches && window.Motion) {
    Motion.animate('#sum', {scale:[1,1.15,1]}, {duration:.28});
    Motion.animate('[data-cell=i16]', {backgroundColor:['#6de6b2','#b7f4dc']}, {duration:.52});
  }
  $('#constraint').hidden = true;
  number.removeAttribute('aria-invalid');
  $('#minus').disabled = count === 0;
  $('#plus').disabled = count === 99;
}
function change(value) { render(value); number.value = count; }
number.addEventListener('input', () => {
  if (/^[0-9]{1,2}$/.test(number.value)) render(Number(number.value));
  else {
    $('#constraint').hidden = false;
    number.setAttribute('aria-invalid','true');
  }
});
number.addEventListener('focus', () => number.select());
number.addEventListener('blur', () => change(count));
number.addEventListener('keydown', event => {
  if (event.key === 'Enter') number.blur();
  if (['ArrowUp','ArrowDown'].includes(event.key)) {
    event.preventDefault();
    change(count + (event.key === 'ArrowUp' ? 1 : -1));
    number.select();
  }
});
$('.h6').addEventListener('click', () => { number.focus(); number.select(); });
$('#plus').addEventListener('click', () => change(count + 1));
$('#minus').addEventListener('click', () => change(count - 1));
$('#reset').addEventListener('click', () => change(4));
change(4);

const commands = { csharp: $('#commands').textContent, rust: 'pwsh -File ./Source/host-rust/preview.ps1' };
const hosts = $$('[data-host]');
hosts.forEach(button => button.addEventListener('click', () => {
  hosts.forEach(host => {
    host.setAttribute('aria-pressed', String(host === button));
    $('#' + host.dataset.host).hidden = host !== button;
  });
  $('#commands').textContent = commands[button.dataset.host];
  $('#copy-status').textContent = '';
}));
$('#copy-code').addEventListener('click', async () => {
  const text = $('#commands').textContent;
  let copied = false;
  try { await navigator.clipboard.writeText(text); copied = true; }
  catch {
    const range = document.createRange();
    range.selectNodeContents($('#commands'));
    const selection = getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
    try { copied = document.execCommand('copy'); } catch { /* 保持选中以便手动复制。 */ }
    if (copied) selection.removeAllRanges();
  }
  if (text === $('#commands').textContent) $('#copy-status').textContent = copied
    ? say('命令已复制。','Command copied.') : say('命令已选中，请手动复制。','Command selected. Copy it manually.');
});

// 视觉效果仅增强页面，关闭动效后保留全部操作和内容。
if (window.Motion) {
  const { animate, inView, scroll } = Motion;
  let off = [];
  function bindMotion() {
    off.forEach(stop => stop());
    off = [];
    if (media.matches) return;
    const fly = animate('.object', { scale:[1,.81], y:['0%','-13%'] }, { ease:'linear' });
    const notes = animate('.callout', { opacity:[1,0] }, { ease:'linear' });
    const options = {target:$('.hero'), offset:['start start','62% start']};
    off.push(scroll(fly, options), scroll(notes, options), () => fly.cancel(), () => notes.cancel());
    off.push(inView('[data-appear]', el => {
      const line = el.classList.contains('flow');
      const transition = animate(el, line ? { opacity:[.35,1],scaleX:[.92,1] } : { opacity:[.36,1], y:[16,0] },
        {duration:.46, ease:[.2,.75,.25,1]});
      off.push(() => transition.cancel());
    },{amount:.04}));
    const picker = animate('.format-tabs', { scale:[.94,1] }, {ease:'linear'});
    off.push(scroll(picker,{target:$('.format-tabs'), offset:['start end','start 64%']}), () => picker.cancel());
  }
  bindMotion();
  media.addEventListener('change',bindMotion);
}
