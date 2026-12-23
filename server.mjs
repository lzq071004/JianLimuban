// 简历可视化编辑器 · 本地服务器（零依赖，Node 18+）
import { createServer } from 'node:http';
import { readFile, writeFile, unlink, stat } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';
import { tmpdir } from 'node:os';

const ROOT = dirname(fileURLToPath(import.meta.url));
const TEMPLATE = join(ROOT, '简历模板.html');   // 原始模板（保持不动）
const EDITOR = join(ROOT, 'editor.html');       // 可视化编辑页面
const OUTPUT = join(ROOT, '我的简历.html');     // 保存后的成品
const STATE_FILE = join(ROOT, '简历内容.json'); // 已填内容（下次打开自动恢复）
const DOCX_SCRIPT = join(ROOT, 'export_docx.py');   // Word 导出脚本（依赖本机 Python + python-docx）
const HOST = '127.0.0.1';
const PORT = 8899;

// ==================== 固定字段映射（占位符 → 表单） ====================
// mode:'all' 替换全部出现处；否则按 nth 替换第 N 处
// 动态区域（技能 / 荣誉 / 教育 / 项目 / 实践 / 工作 / 附件行）由 state.lists 驱动，不在本表内
const FIELDS = [
  // —— 第 1 页 · 封面 ——
  { id:'company',    page:'cover',     label:'应聘单位', token:'【XX 公司 / 单位名称】' },
  { id:'job',        page:'cover',     label:'应聘岗位', token:'【XX 岗位】' },
  { id:'name',       page:'cover',     label:'姓名（封面 / 求职信 / 简历共用）', token:'【姓名】', mode:'all' },
  { id:'seal',       page:'cover',     label:'印章姓氏（一个字）', token:'【姓】', mode:'all', width:'5em' },
  { id:'intent',     page:'cover',     label:'意向岗位', token:'【意向岗位，如：前端开发工程师】', mode:'all' },
  { id:'phone',      page:'cover',     label:'电话', token:'【电话：138-0000-0000】', mode:'all' },
  { id:'email',      page:'cover',     label:'邮箱', token:'【邮箱：name@example.com】', mode:'all' },
  { id:'city',       page:'cover',     label:'现居城市', token:'【现居：上海】', mode:'all' },
  { id:'coverDate',  page:'cover',     label:'封面日期（如 2025 年 3 月）', token:'【2025 年 X 月】' },
  // —— 第 2 页 · 求职信 ——
  { id:'salutation', page:'letter',    label:'收信称呼', token:'【招聘负责人 / 单位名称】' },
  { id:'letterJob',  page:'letter',    label:'应聘岗位名称', token:'【岗位名称】', mode:'all' },
  { id:'gradTime',   page:'letter',    label:'毕业时间', token:'【毕业时间】' },
  { id:'school',     page:'letter',    label:'学校名称（仅求职信用；教育背景里的学校请在“教育背景”组填）', token:'【学校名称】', nth:1 },
  { id:'letterMajor',page:'letter',    label:'专业名称', token:'【专业名称】' },
  { id:'letterBg',   page:'letter',    label:'背景一句话', token:'【用一句话介绍与岗位相关的核心背景，如：有 X 年相关项目经验 / 专业方向与岗位高度对口】', textarea:true },
  { id:'letterExp1', page:'letter',    label:'经历与能力一', token:'【主要经历与能力一，如：负责过 XX 项目，取得 XX 成果】', textarea:true },
  { id:'letterExp2', page:'letter',    label:'经历与能力二', token:'【主要经历与能力二，如：担任 XX 职务 / 获得 XX 荣誉】', textarea:true },
  { id:'letterQ',    page:'letter',    label:'匹配素质', token:'【与岗位匹配的技能与素质，如：良好的沟通协作能力与责任心】', textarea:true },
  { id:'letterDate', page:'letter',    label:'落款日期', token:'【2025 年 X 月 X 日】' },
  // —— 第 3 页 · 简历 · 左栏 ——
  { id:'gender',     page:'basic',     label:'性别', token:'【男 / 女】' },
  { id:'birth',      page:'basic',     label:'出生年月', token:'【2003.06】' },
  { id:'nation',     page:'basic',     label:'民族', token:'【汉族】' },
  { id:'origin',     page:'basic',     label:'籍贯', token:'【浙江杭州】' },
  { id:'politics',   page:'basic',     label:'政治面貌', token:'【中共党员】' },
  { id:'degree',     page:'basic',     label:'最高学历（仅基本情况用；教育背景的学历请在“教育背景”组填）', token:'【本科】', nth:1 },
  { id:'selfEval',   page:'about',     label:'自我评价（2～3 行）', token:'【用 2～3 行概括性格特质、做事风格与核心竞争力，注意与岗位呼应。】', textarea:true },
  { id:'hobby',      page:'about',     label:'兴趣爱好', token:'【阅读｜羽毛球｜摄影】' },
  // —— 第 3 页 · 简历 · 主栏 ——
  { id:'city2',      page:'objective', label:'期望城市', token:'【上海】' },
  { id:'salary',     page:'objective', label:'期望薪资', token:'【面议】' },
  { id:'workType',   page:'objective', label:'工作性质', token:'【全职 / 实习】' },
  { id:'onboard',    page:'objective', label:'到岗时间', token:'【随时到岗】' },
  { id:'decl',       page:'objective', label:'求职宣言（一句话）', token:'【一句话概括你的优势与求职目标。】', textarea:true },
  // —— 第 4 页 · 附件 ——
  { id:'aNote', page:'appendix', label:'备注（可选）', token:'【备注（可选）：如“以上证书原件备查”“作品集链接：xxx”。】', textarea:true },
];

// ==================== 动态区域（模板中以注释标记） ====================
// kind: skill(名称+等级) / plain(按序替换字段) / entry(plain+要点列表) / appendix(plain+自动行号)
// closeTag: 条目原型块的结束标签，用于把区域尾部（如 </ul></section>）与最后一个原型分开
const REGIONS = {
  skillsA:  { kind:'skill',    closeTag:'</li>',      fields:[] },
  skillsB:  { kind:'skill',    closeTag:'</li>',      fields:[] },
  honors:   { kind:'plain',    closeTag:'</li>',      fields:['y','t'] },
  edus:     { kind:'plain',    closeTag:'</article>', fields:['school','time','degree','major','courses'] },
  projects: { kind:'entry',    closeTag:'</article>', fields:['name','time','role','desc'] },
  socials:  { kind:'entry',    closeTag:'</article>', fields:['name','time','role'] },
  works:    { kind:'entry',    closeTag:'</article>', fields:['name','time','role','form'] },
  appendix: { kind:'appendix', closeTag:'</tr>',      fields:['name','org','count'] },
};

const newEntry = () => ({ name:'', time:'', role:'', desc:'', bullets:['',''] });
const DEFAULTS = {
  skillsA: [{ name:'', lv:4 }, { name:'', lv:3 }, { name:'', lv:3 }],
  skillsB: [{ name:'', lv:4 }],
  honors:  [{ y:'', t:'' }, { y:'', t:'' }],
  edus:    [{ school:'', time:'', degree:'', major:'', courses:'' }],
  projects:[ newEntry(), newEntry() ],
  socials: [ newEntry() ],
  works:   [{ name:'', time:'', role:'', form:'', bullets:['',''] }],
  appendix:[ { name:'', org:'', count:'' }, { name:'', org:'', count:'' }, { name:'', org:'', count:'' }, { name:'', org:'', count:'' }, { name:'', org:'', count:'' }, { name:'', org:'', count:'' } ],
  customs: [],
};

// ==================== 渲染 ====================
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;' }[c]));
const clamp = (n, a, b) => Math.min(b, Math.max(a, n));
const CN = ['零','一','二','三','四','五','六','七','八','九'];
function cnNum(n) {
  if (n < 1) return '';
  if (n < 10) return CN[n];
  if (n < 20) return '十' + (n % 10 ? CN[n % 10] : '');
  return CN[Math.floor(n / 10)] + '十' + (n % 10 ? CN[n % 10] : '');
}

// 按出现顺序替换模板中的第 N 个【…】占位符；值为空则保留占位符
function replaceTokens(t, values) {
  let i = 0;
  return t.replace(/【[^】]*】/g, function (m) {
    const v = values[i];
    i += 1;
    return (v != null && String(v).trim() !== '') ? esc(v) : m;
  });
}

function renderItem(r, t, item, idx) {
  let h = t;
  if (r.kind === 'skill') {
    if (item && item.name) h = replaceTokens(h, [item.name]);
    const lv = Number(item && item.lv);
    h = h.replace(/--lv:\d/, Number.isFinite(lv) ? `--lv:${clamp(lv,1,5)}` : '--lv:3');
    return h;
  }
  if (r.kind === 'appendix') {
    h = replaceTokens(h, [item.name, item.org, item.count]);
    h = h.replace(/<td class="c">[^<]*<\/td>/, `<td class="c">${cnNum(idx + 1)}</td>`);
    return h;
  }
  h = replaceTokens(h, r.fields.map(k => (item ? item[k] : '')));
  if (r.kind === 'entry' && Array.isArray(item.bullets)) {
    const ulMatch = h.match(/<ul class="entry-bullets">[\s\S]*?<\/ul>/);
    if (ulMatch) {
      if (item.bullets.length === 0) {
        h = h.replace(ulMatch[0], '');
      } else {
        const lis = ulMatch[0].match(/<li>[\s\S]*?<\/li>/g) || [];
        const newLis = item.bullets.map((b, bi) => {
          const proto = lis[Math.min(bi, lis.length - 1)] || '<li>【要点】</li>';
          const v = String(b == null ? '' : b).trim();
          if (v) return proto.replace(/【[^】]*】/, () => esc(v));
          return bi < lis.length ? proto : proto.replace(/【[^】]*】/, '【要点】');
        });
        h = h.replace(ulMatch[0], '<ul class="entry-bullets">' + newLis.join('') + '</ul>');
      }
    }
  }
  return h;
}

// 重建一个动态区域；items 为 null 时保持模板原样（未改动）
// 区域 = 前缀（如栏目标题/表头）+ N 个 @item 原型 + 后缀（如 </ul></section>）；items 为空数组时整节消失
function renderRegion(tpl, key, items) {
  const r = REGIONS[key];
  const open = `<!-- @region ${key} -->`;
  const close = `<!-- @endregion ${key} -->`;
  const oi = tpl.indexOf(open);
  if (oi < 0) return tpl;
  const start = oi + open.length;
  const ei = tpl.indexOf(close, start);
  if (ei < 0) return tpl;
  if (items == null) return tpl;
  const inner = tpl.slice(start, ei);
  const mark = '<!-- @item -->';
  const fi = inner.indexOf(mark);
  if (fi < 0) return tpl;
  const prefix = inner.slice(0, fi).trim();
  const parts = inner.slice(fi + mark.length).split(mark);
  let suffix = '';
  if (r.closeTag) {
    let last = parts[parts.length - 1];
    let tail = '';
    const cut = last.lastIndexOf('<!--');
    if (cut >= 0) { tail = last.slice(cut); last = last.slice(0, cut); }
    const si = last.lastIndexOf(r.closeTag);
    if (si >= 0) {
      suffix = (last.slice(si + r.closeTag.length) + tail).trim();
      parts[parts.length - 1] = last.slice(0, si + r.closeTag.length);
    }
  }
  const tpls = parts.map(s => s.trim());
  const out = items.length
    ? [prefix, ...items.map((item, i) => renderItem(r, tpls[Math.min(i, tpls.length - 1)] || '', item, i)), suffix].filter(Boolean).join('\n')
    : '';
  return tpl.slice(0, oi) + out + tpl.slice(ei + close.length);
}

// 自定义栏目：注入到 <!-- @custom-sections --> 处（简历页底部、通栏）
function renderCustoms(tpl, customs) {
  const list = (customs || []).filter(c => c && (String(c.title || '').trim() || String(c.content || '').trim()));
  if (!list.length) return tpl.replace('<!-- @custom-sections -->', '');
  const secs = list.map(c => {
    const title = String(c.title || '').trim() || '自定义栏目';
    const lines = String(c.content || '').split(/\n+/).map(s => s.trim()).filter(Boolean);
    const ps = (lines.length ? lines : ['　']).map(l =>
      `<p style="font:400 9.5pt/1.9 'Microsoft YaHei','PingFang SC',sans-serif;color:#2b2722;margin:0 0 1.5mm;">${esc(l)}</p>`).join('');
    return `<section class="sec sec-wide" style="margin-top:5mm;">\n<h2 class="sec-title">${esc(title)}</h2>\n${ps}\n</section>`;
  }).join('\n');
  return tpl.replace('<!-- @custom-sections -->', secs);
}

const defaultState = () => ({ fields:{}, lists:JSON.parse(JSON.stringify(DEFAULTS)), accent:'cinnabar', style:'classic', photo:'', seal:'', sign:'' });
const nthReplace = (html, token, val, nth) => {
  const n = nth == null ? 1 : nth;
  const parts = html.split(token);
  if (parts.length - 1 < n) return html;
  return parts.slice(0, n).join(token) + val + parts.slice(n).join(token);
};

let tplCache = null, tplMtime = 0;
async function template() {
  const { mtimeMs } = await stat(TEMPLATE);
  if (!tplCache || mtimeMs !== tplMtime) { tplCache = await readFile(TEMPLATE, 'utf8'); tplMtime = mtimeMs; }
  return tplCache;
}

// ==================== A4 自动适配引擎（按填入量动态调整版面，防止超出 A4） ====================
const FIT_BLOCK = `
<style>
/* 第一步：收紧排版（字号不变） */
body .sheet.fit-tight { padding: 10mm 14mm; }
.fit-tight .masthead { margin-bottom: 4mm; }
.fit-tight .rule-double { margin-bottom: 3mm; }
.fit-tight .sec { margin-bottom: 3.5mm; }
.fit-tight .columns { gap: 5mm; }
.fit-tight .kv, .fit-tight .kv-compact, .fit-tight .mh-contact,
.fit-tight .entry-sub, .fit-tight .entry-desc, .fit-tight .entry-bullets li { line-height: 1.55; }
.fit-tight .entry-bullets li { margin-bottom: 1mm; }
.fit-tight .kv-compact { margin-bottom: 1mm; }
.fit-tight .photo { width: 20mm; height: 28mm; margin-bottom: 2mm; }
.fit-tight .meter { height: 2.6mm; }
.fit-tight .attach-table th, .fit-tight .attach-table td { padding: 2.4mm 2mm; }
.fit-tight .cert-card { margin-bottom: 3mm; }
.fit-tight .sign-area { margin-top: 4mm; }
/* 打印兜底：跨页时在栏目/条目边界断开，不切行 */
.sec, .entry, .cert-card, .attach-table tr, .sign-line { break-inside: avoid; }
</style>
<script>
(function () {
  var MAX = 1122; /* 297mm @ 96dpi，留 1px 容差 */
  var timer = null;
  function fit() {
    if (document.querySelector('.sheet.fit-split')) return; /* 已拆分过，无需重排 */
    var sheets = document.querySelectorAll('.sheet');
    var i, s;
    for (i = 0; i < sheets.length; i++) {
      s = sheets[i];
      var old = s.querySelector(':scope > .sheet-fit');
      if (old) { while (old.firstChild) s.insertBefore(old.firstChild, old); s.removeChild(old); }
      s.classList.remove('fit-tight');
      s.style.overflow = '';
    }
    /* 第一步：超页的页面收紧间距 */
    for (i = 0; i < sheets.length; i++) {
      s = sheets[i];
      if (s.scrollHeight <= MAX + 2) continue;
      s.classList.add('fit-tight');
    }
    /* 第二步：仍超页 → 等比缩小；超得太多（>1.6 倍）→ 按栏目拆分成多页 */
    for (i = 0; i < sheets.length; i++) {
      s = sheets[i];
      if (s.scrollHeight <= MAX + 2) continue;
      var need = (MAX - 2) / s.scrollHeight;
      if (need >= 0.62) {
        var d = document.createElement('div');
        d.className = 'sheet-fit';
        while (s.firstChild) d.appendChild(s.firstChild);
        s.appendChild(d);
        d.style.transform = 'scale(' + need + ')';
        d.style.transformOrigin = 'top left';
        d.style.width = (100 / need) + '%';
        d.style.marginBottom = '-' + Math.round(d.scrollHeight * (1 - need)) + 'px';
        s.style.overflow = 'hidden';
      } else {
        splitSheet(s);
      }
    }
  }
  function measure(el, width) { /* 临时挂载测量高度 */
    var host = document.createElement('div');
    host.style.cssText = 'position:absolute;left:-9999px;top:0;visibility:hidden;width:' + width + 'px';
    document.body.appendChild(host);
    host.appendChild(el);
    var h = el.scrollHeight;
    host.removeChild(el);
    host.remove();
    return h;
  }
  function expand(node, s) { /* 把过大的原子块拆成可独立成页的小块 */
    if (node.__splitTried) return null;
    node.__splitTried = true;
    var width = s.clientWidth;
    if (node.classList.contains('sec')) {
      var h2 = node.querySelector('h2, .sec-title');
      var blocks = [];
      for (var i = 0; i < node.children.length; i++) {
        var c = node.children[i];
        if (c === h2) continue;
        if (c.tagName === 'UL' || c.tagName === 'OL') { for (var j = 0; j < c.children.length; j++) blocks.push(c.children[j]); }
        else blocks.push(c);
      }
      var ulProto = node.querySelector('ul, ol');
      var secs = [], cur = null, curUl = null, n = 0;
      function flush() { if (cur && n > 0) secs.push(cur); cur = null; curUl = null; n = 0; }
      for (var k = 0; k < blocks.length; k++) {
        var b = blocks[k];
        if (!cur) { cur = node.cloneNode(false); if (h2) cur.appendChild(h2.cloneNode(true)); }
        if (b.tagName === 'LI') {
          if (!curUl) { curUl = ulProto ? ulProto.cloneNode(false) : document.createElement('ul'); cur.appendChild(curUl); }
          curUl.appendChild(b);
        } else { curUl = null; cur.appendChild(b); }
        n++;
        if (n > 1 && measure(cur, width) > MAX + 2) {
          if (b.tagName === 'LI') { curUl.removeChild(b); if (!curUl.children.length) cur.removeChild(curUl); }
          else cur.removeChild(b);
          flush();
          blocks.splice(k + 1, 0, b); /* 下一轮重新处理最后这一块 */
        }
      }
      flush();
      return secs;
    }
    if (node.classList.contains('attach-table')) {
      var thead = node.querySelector('thead');
      var trs = node.querySelectorAll('tbody tr');
      var tables = [], cur2 = null;
      for (var m = 0; m < trs.length; m++) {
        if (!cur2) { cur2 = node.cloneNode(false); if (thead) cur2.appendChild(thead.cloneNode(true)); cur2.appendChild(document.createElement('tbody')); }
        cur2.querySelector('tbody').appendChild(trs[m]);
        if (measure(cur2, width) > MAX + 2) { cur2.querySelector('tbody').removeChild(trs[m]); tables.push(cur2); cur2 = null; m--; }
      }
      if (cur2) tables.push(cur2);
      return tables;
    }
    return null;
  }
  function splitSheet(s) { /* 把一张超长的纸拆成多张 A4，按栏目边界断开 */
    var atoms = [];
    (function walk(root) {
      for (var i = 0; i < root.children.length; i++) {
        var el = root.children[i];
        var cls = el.classList;
        if (cls.contains('masthead') || cls.contains('sec') || cls.contains('attach-table') || cls.contains('cert-grid') || cls.contains('appendix-decl') || cls.contains('sign-line')) { atoms.push(el); }
        else walk(el);
      }
    })(s);
    var pages = [];
    function newPage() { /* 挂到文档里（屏幕外）才能量高度 */
      var c = s.cloneNode(false);
      c.classList.add('fit-split');
      c.style.cssText = 'position:absolute;left:-9999px;top:0;visibility:hidden;';
      var w = document.createElement('div');
      w.className = 'sheet-fit';
      c.appendChild(w);
      document.body.appendChild(c);
      pages.push(c);
      return c;
    }
    function place(node, force) {
      var last = pages[pages.length - 1];
      if (!last) last = newPage();
      var w = last.querySelector('.sheet-fit');
      w.appendChild(node);
      if (last.scrollHeight > MAX + 2) {
        w.removeChild(node);
        var canSplit = !node.__splitTried && (node.classList.contains('sec') || node.classList.contains('attach-table'));
        if (!w.firstChild && canSplit) {
          var sub = expand(node, s);
          if (sub && sub.length) { for (var u = 0; u < sub.length; u++) place(sub[u], false); return; }
        }
        if (w.firstChild || force) {
          last = newPage();
          w = last.querySelector('.sheet-fit');
          w.appendChild(node);
          if (last.scrollHeight > MAX + 2 && canSplit) {
            w.removeChild(node);
            var sub2 = expand(node, s);
            if (sub2 && sub2.length) { for (var v = 0; v < sub2.length; v++) place(sub2[v], false); return; }
            w.appendChild(node); /* 无法再拆，接受自然分页 */
          }
        } else {
          w.appendChild(node); /* 单块超过一页，接受自然分页 */
        }
      }
    }
    for (var a = 0; a < atoms.length; a++) {
      var isMast = atoms[a].classList.contains('masthead');
      place(atoms[a], isMast && pages.length === 0);
    }
    (function clean(root) { /* 清掉被搬空的容器 */
      var kids = [];
      for (var i = 0; i < root.children.length; i++) kids.push(root.children[i]);
      for (var k = 0; k < kids.length; k++) clean(kids[k]);
      if (root !== s && root.children.length === 0) {
        var c2 = root.classList;
        if (c2.contains('columns') || c2.contains('rail') || c2.contains('main') || c2.contains('skill-group') || root.tagName === 'UL' || root.tagName === 'OL') root.parentNode && root.parentNode.removeChild(root);
      }
    })(s);
    var frag = document.createDocumentFragment();
    for (var p = 0; p < pages.length; p++) { pages[p].style.cssText = ''; frag.appendChild(pages[p]); }
    s.parentNode.insertBefore(frag, s);
    s.parentNode.removeChild(s);
  }
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', fit);
  } else { fit(); }
  window.addEventListener('resize', function () {
    if (timer) clearTimeout(timer);
    timer = setTimeout(fit, 150);
  });
})();
</script>`;

function render(tpl, state) {
  const fields = state.fields || {};
  const lists = state.lists || {};
  const accent = ['cinnabar','indigo','forest'].includes(state.accent) ? state.accent : 'cinnabar';
  let html = tpl.replace('data-accent="cinnabar"', `data-accent="${accent}"`);
  const style = ['classic','modern','ink'].includes(state.style) ? state.style : 'classic';
  html = html.replace('data-style="classic"', `data-style="${style}"`);
  // 印章图片：替换封面与眉栏的文字印章（不传图片则保留【姓】文字印章）
  if (typeof state.seal === 'string' && state.seal.startsWith('data:image/')) {
    html = html.split('<div class="seal" aria-hidden="true"><span>【姓】</span></div>')
               .join(`<div class="seal seal-img" aria-hidden="true" style="background-image:url('${state.seal}')"></div>`);
  }
  // 手写签名：求职信落款 + 附件页承诺处（不传图片则保留“（手写签名）”提示文字）
  if (typeof state.sign === 'string' && state.sign.startsWith('data:image/')) {
    html = html.split('<!-- @sign -->（手写签名）')
               .join(`<img class="sign-img" src="${state.sign}" alt="手写签名">`);
  }
  for (const key of Object.keys(REGIONS)) html = renderRegion(html, key, lists[key]);
  // 技能区两个分组都删光时，整节「特长技能」消失
  if (Array.isArray(lists.skillsA) && lists.skillsA.length === 0 && Array.isArray(lists.skillsB) && lists.skillsB.length === 0) {
    html = html.replace(/<section class="sec" id="skills">[\s\S]*?<\/section>/, '');
  }
  // 附件证书图集：带图片的附件行在表格下方生成缩略图
  const certImgs = (lists.appendix || []).filter(a => a && typeof a.img === 'string' && a.img.startsWith('data:image/'));
  if (certImgs.length) {
    const cards = certImgs.map(a =>
      `<figure class="cert-card"><img src="${a.img}" alt=""><figcaption class="cert-cap">${esc(a.name || '')}${a.org ? ' · ' + esc(a.org) : ''}</figcaption></figure>`).join('\n');
    html = html.replace('<!-- @cert-grid -->', `<div class="cert-grid">${cards}</div>`);
  } else {
    html = html.replace('<!-- @cert-grid -->', '');
  }
  for (const f of FIELDS) {
    const v = fields[f.id];
    if (v == null || String(v).trim() === '') continue;
    html = f.mode === 'all' ? html.split(f.token).join(esc(v)) : nthReplace(html, f.token, esc(v), f.nth);
  }
  html = renderCustoms(html, lists.customs);
  if (typeof state.photo === 'string' && state.photo.startsWith('data:image/')) {
    html = html.replace(/<div class="photo">[\s\S]*?<\/div>/,
      `<img src="${state.photo}" alt="证件照" style="width:22mm;height:31mm;object-fit:cover;display:block;margin:0 auto 3mm;">`);
  }
  // A4 自动适配引擎：随填写量自动调整版面
  html = html.replace('</body>', FIT_BLOCK + '</body>');
  return html;
}

// ==================== HTTP ====================
function readBody(req, limit = 10 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    let size = 0; const chunks = [];
    req.on('data', c => { size += c.length; if (size > limit) { reject(new Error('body too large')); req.destroy(); } else chunks.push(c); });
    req.on('end', () => resolve(Buffer.concat(chunks).toString('utf8')));
    req.on('error', reject);
  });
}

function normalizeState(state) {
  const base = defaultState();
  const lists = { ...base.lists };
  if (state.lists && typeof state.lists === 'object') {
    for (const k of Object.keys(lists)) {
      if (Array.isArray(state.lists[k])) lists[k] = state.lists[k];
    }
  }
  return { ...base, ...state, lists };
}

// ==================== 多格式导出 ====================
function findPython(){
  const cands = [
    process.env.PYTHON,
    'python',
    'C:/Users/li193/.dsh/dsh-runtimes/dsh-primary-runtime/dependencies/python/python.exe',
  ].filter(Boolean);
  for (const c of cands){
    try { const r = spawnSync(c, ['--version'], { timeout: 8000 }); if (!r.error && r.status === 0) return c; } catch { /* 下一个 */ }
  }
  return null;
}
function findChrome(){
  const cands = [
    process.env.CHROME_PATH,
    'C:/Program Files/Google/Chrome/Application/chrome.exe',
    'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe',
    'C:/Program Files/Microsoft/Edge/Application/msedge.exe',
    'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe',
  ].filter(Boolean);
  return cands.find(c => existsSync(c)) || null;
}
function txtLine(L, k, v){ if (v != null && String(v).trim() !== '') L.push(`${k}：${String(v).trim()}`); }
function buildText(state){
  const f = state.fields || {}, lists = state.lists || {};
  const L = [];
  const lvTxt = n => ['', '了解', '一般', '熟练', '精通', '专家'][Math.max(1, Math.min(5, n | 0))] || '熟练';
  L.push('================ 个人简历（文本版） ================'); L.push('');
  txtLine(L, '姓名', f.name); txtLine(L, '性别', f.gender); txtLine(L, '出生年月', f.birth);
  txtLine(L, '民族', f.nation); txtLine(L, '籍贯', f.origin); txtLine(L, '政治面貌', f.politics);
  txtLine(L, '最高学历', f.degree); txtLine(L, '电话', f.phone); txtLine(L, '邮箱', f.email); txtLine(L, '现居', f.city);
  L.push('');
  txtLine(L, '求职意向', f.intent || f.job); txtLine(L, '期望城市', f.city2); txtLine(L, '期望薪资', f.salary);
  txtLine(L, '工作性质', f.workType); txtLine(L, '到岗时间', f.onboard);
  if (f.decl && String(f.decl).trim()){ L.push(''); L.push('求职宣言：' + String(f.decl).trim()); }
  L.push(''); txtLine(L, '毕业院校', f.school); txtLine(L, '毕业时间', f.gradTime);
  L.push('———— 教育经历 ————');
  (lists.edus || []).forEach((e, i) => {
    L.push(`（${i + 1}）${[e.school, e.degree, e.major, e.time].filter(x => x && String(x).trim()).join(' · ')}`);
    if (e.courses && String(e.courses).trim()) L.push('主修课程：' + String(e.courses).trim());
  });
  L.push('———— 特长技能 ————');
  [...(lists.skillsA || []), ...(lists.skillsB || [])].forEach(s => {
    if ((s.name || '').trim()) L.push(`${s.name}（${lvTxt(s.lv)}）`);
  });
  L.push('———— 项目经历 ————');
  (lists.projects || []).forEach((p, i) => {
    L.push(`（${i + 1}）${[p.name, p.role && ('担任：' + p.role), p.time].filter(x => x && String(x).trim()).join(' · ')}`);
    if (p.desc && String(p.desc).trim()) L.push('简介：' + String(p.desc).trim());
    (p.bullets || []).forEach(b => { if (b && String(b).trim()) L.push('  · ' + String(b).trim()); });
  });
  L.push('———— 社会实践经历 ————');
  (lists.socials || []).forEach((s, i) => L.push(`（${i + 1}）${[s.name, s.role, s.time].filter(x => x && String(x).trim()).join(' · ')}`));
  L.push('———— 培训 / 工作经历 ————');
  (lists.works || []).forEach((w, i) => L.push(`（${i + 1}）${[w.name, w.role, w.time].filter(x => x && String(x).trim()).join(' · ')}`));
  L.push('———— 荣誉奖励 ————');
  (lists.honors || []).forEach((h, i) => L.push(`（${i + 1}）${[h.y, h.t].filter(x => x && String(x).trim()).join(' · ')}`));
  L.push('———— 自我评价 / 兴趣爱好 ————');
  txtLine(L, '自我评价', f.selfEval); txtLine(L, '兴趣爱好', f.hobby);
  (lists.customs || []).forEach(c => {
    if ((c.title || '').trim()){ L.push('———— ' + c.title + ' ————'); L.push(String(c.content || '').trim()); }
  });
  L.push('———— 附件清单 ————');
  (lists.appendix || []).forEach((a, i) => L.push(`${cnNum(i + 1)}、${[a.name, a.org && ('（' + a.org + '）'), a.count && ('× ' + a.count)].filter(x => x && String(x).trim()).join(' ')}`));
  return L.join('\n');
}

const server = createServer(async (req, res) => {
  const send = (code, body, type = 'application/json; charset=utf-8') => { res.writeHead(code, { 'Content-Type': type, 'Cache-Control': 'no-store' }); res.end(body); };
  try {
    const u = new URL(req.url, `http://${HOST}:${PORT}`);
    const p = decodeURIComponent(u.pathname);

    if (p === '/')                      return send(200, await readFile(EDITOR, 'utf8'), 'text/html; charset=utf-8');
    if (p === '/fields.js')             return send(200, `window.FIELDS=${JSON.stringify(FIELDS)};\nwindow.DEFAULTS=${JSON.stringify(DEFAULTS)};`, 'text/javascript; charset=utf-8');
    if (p === '/简历模板.html')          return send(200, await template(), 'text/html; charset=utf-8');
    if (p === '/我的简历.html') {
      if (existsSync(OUTPUT)) return send(200, await readFile(OUTPUT, 'utf8'), 'text/html; charset=utf-8');
      return send(200, render(await template(), defaultState()), 'text/html; charset=utf-8');
    }
    if (p === '/api/state' && req.method === 'GET') {
      if (!existsSync(STATE_FILE)) return send(200, JSON.stringify(defaultState()));
      const saved = normalizeState(JSON.parse(await readFile(STATE_FILE, 'utf8')));
      return send(200, JSON.stringify(saved));
    }
    if (p === '/api/preview' && req.method === 'POST') {
      const state = normalizeState(JSON.parse(await readBody(req)));
      return send(200, render(await template(), state), 'text/html; charset=utf-8');
    }
    if (p === '/api/save' && req.method === 'POST') {
      const state = normalizeState(JSON.parse(await readBody(req)));
      await writeFile(OUTPUT, render(await template(), state), 'utf8');
      await writeFile(STATE_FILE, JSON.stringify(state), 'utf8');
      return send(200, JSON.stringify({ ok:true, file:'我的简历.html' }));
    }
    if (p === '/api/reset' && req.method === 'POST') {
      if (existsSync(OUTPUT)) await unlink(OUTPUT);
      if (existsSync(STATE_FILE)) await unlink(STATE_FILE);
      return send(200, JSON.stringify({ ok:true, state: defaultState() }));
    }
    if (p === '/api/export' && req.method === 'POST') {
      const fmt = u.searchParams.get('fmt') || 'html';
      const state = normalizeState(JSON.parse(await readBody(req)));
      const tpl = await template();
      const html = render(tpl, state);
      const attach = (type, name) => ({ 'Content-Type': type, 'Content-Disposition': `attachment; filename="${name}"` });
      if (fmt === 'html') { res.writeHead(200, attach('text/html; charset=utf-8', 'resume.html')); res.end(html); return; }
      if (fmt === 'txt')  { res.writeHead(200, attach('text/plain; charset=utf-8', 'resume.txt')); res.end('\uFEFF' + buildText(state)); return; }
      if (fmt === 'docx') {
        const py = findPython();
        if (!py) return send(500, JSON.stringify({ error: '未找到 Python，无法导出 Word' }));
        const t = Date.now();
        const inF = join(tmpdir(), `dsh-resume-${t}.json`);
        const outF = join(tmpdir(), `dsh-resume-${t}.docx`);
        await writeFile(inF, JSON.stringify(state), 'utf8');
        const r = spawnSync(py, [DOCX_SCRIPT, inF, outF], { timeout: 30000 });
        await unlink(inF).catch(() => {});
        if (r.error || r.status !== 0) return send(500, JSON.stringify({ error: 'Word 导出失败：' + String((r.stderr && r.stderr.toString()) || (r.error && r.error.message) || r.status) }));
        const buf = await readFile(outF);
        await unlink(outF).catch(() => {});
        res.writeHead(200, attach('application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'resume.docx'));
        res.end(buf); return;
      }
      if (fmt === 'pdf') {
        const chrome = findChrome();
        if (!chrome) return send(500, JSON.stringify({ error: '未找到 Chrome/Edge，无法导出 PDF；请点「打印」用浏览器导出' }));
        const t = Date.now();
        const inF = join(tmpdir(), `dsh-resume-${t}.html`);
        const outF = join(tmpdir(), `dsh-resume-${t}.pdf`);
        await writeFile(inF, html, 'utf8');
        const r = spawnSync(chrome, [
          '--headless=new', '--disable-gpu', '--print-to-pdf-no-header',
          `--user-data-dir=${join(tmpdir(), `dsh-chrome-${t}`)}`,
          `--print-to-pdf=${outF}`,
          'file:///' + inF.replace(/\\/g, '/'),
        ], { timeout: 60000 });
        await unlink(inF).catch(() => {});
        if (r.error || r.status !== 0 || !existsSync(outF)) return send(500, JSON.stringify({ error: 'PDF 导出失败：请点「打印」用浏览器导出' }));
        const buf = await readFile(outF);
        await unlink(outF).catch(() => {});
        res.writeHead(200, attach('application/pdf', 'resume.pdf'));
        res.end(buf); return;
      }
      return send(400, JSON.stringify({ error: '未知格式：' + fmt }));
    }
    send(404, JSON.stringify({ error:'not found' }));
  } catch (e) {
    try { send(500, JSON.stringify({ error: String((e && e.message) || e) })); } catch { /* ignore */ }
  }
});

server.listen(PORT, HOST, () => console.log(`简历编辑器已启动: http://${HOST}:${PORT}/`));
