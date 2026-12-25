// DocGo 文档生成网站 - Node.js 服务端
// 依赖：docx / exceljs / pptxgenjs（生成 Office 文件），其余用内置模块
const http = require('http');
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const { Document, Packer, Paragraph, TextRun, AlignmentType, Header, Footer, PageNumber } = require('docx');
const ExcelJS = require('exceljs');
const PptxGenJS = require('pptxgenjs');

const PORT = process.env.PORT || 3000;
const INDEX = path.join(__dirname, 'public', 'index.html');

/* ---------------- 工具 ---------------- */
const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
function sendJSON(res, code, obj) {
  const b = Buffer.from(JSON.stringify(obj));
  res.writeHead(code, { 'Content-Type': 'application/json; charset=utf-8', 'Content-Length': b.length });
  res.end(b);
}
function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = []; let size = 0;
    req.on('data', c => { size += c.length; if (size > 30 * 1024 * 1024) { reject(new Error('文件太大（上限30MB）')); req.destroy(); } else chunks.push(c); });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}
async function readJSON(req) {
  const b = await readBody(req);
  try { return JSON.parse(b.toString('utf8') || '{}'); } catch { throw new Error('请求格式错误'); }
}

/* ---------------- 离线文本处理 ---------------- */
const SYN = [
  ['非常重要', '十分重要'], ['很多', '诸多'], ['因为', '由于'], ['所以', '因此'], ['但是', '然而'],
  ['进行', '开展'], ['使用', '运用'], ['通过', '借助'], ['提高', '提升'], ['增加', '增长'],
  ['减少', '降低'], ['问题', '难题'], ['方法', '途径'], ['影响', '作用'], ['认为', '指出'],
  ['现在', '目前'], ['以后', '今后'], ['以前', '此前'], ['非常', '十分'], ['特别', '尤其'],
  ['大概', '大约'], ['肯定', '必然'], ['可能', '或许'], ['应该', '应当'], ['需要', '亟需'],
  ['显示', '表明'], ['说明', '阐述'], ['研究', '探讨'], ['分析', '剖析'], ['总结', '归纳'],
  ['首先', '第一'], ['其次', '第二'], ['最后', '最终'], ['总之', '综上所述'], ['比如', '例如'],
  ['还有', '此外'], ['同时', '与此同时'], ['为了', '为'], ['关于', '就'], ['对于', '针对'],
];
function fixText(t) {
  let s = String(t || '');
  s = s.replace(/\r\n/g, '\n').replace(/[ \t]+/g, ' ')
    .replace(/([，。；：！？、])\1+/g, '$1')
    .replace(/([^\n])\n(?=[^\n])/g, '$1\n')
    .replace(/,(\S)/g, '，$1').replace(/\.(\s|$)/g, '。$1')
    .replace(/;(\S)/g, '；$1').replace(/:(\S)/g, '：$1')
    .replace(/\?(\s|$)/g, '？$1').replace(/!(\s|$)/g, '！$1')
    .replace(/([\u4e00-\u9fa5])\s+([\u4e00-\u9fa5])/g, '$1$2')
    .replace(/的的/g, '的').replace(/了了/g, '了').replace(/是是/g, '是')
    .replace(/\n{3,}/g, '\n\n').trim();
  // 句末补句号
  s = s.split('\n').map(line => {
    const l = line.trim();
    if (l.length > 8 && !/[。！？；：、,.!?;:”’）)]$/.test(l) && !/^#{1,3}\s/.test(l)) return l + '。';
    return line;
  }).join('\n');
  return s;
}
function applySyn(s, strength) {
  let out = s;
  for (const [a, b] of SYN) {
    if (strength === 'light' && Math.random() < 0.5) continue;
    out = out.split(a).join(b);
  }
  return out;
}
function offlinePolish(text, mode) {
  const t = fixText(text);
  if (mode === 'fix') return t;
  if (mode === 'polish') return applySyn(t, 'light');
  if (mode === 'rewrite' || mode === 'reduce') {
    let s = applySyn(t, 'full');
    s = s.replace(/把([^，。；]{2,20})进行/g, '对$1加以')
      .replace(/是([^，。；]{2,20})的/g, '属于$1')
      .replace(/有([^，。；]{2,15})的作用/g, '发挥$1作用');
    if (mode === 'reduce') {
      // 句式微调：长句在逗号处换连接词
      s = s.split('\n').map(p => p.replace(/，(同时|此外|与此同时)/g, '；$1')).join('\n');
    }
    return s;
  }
  if (mode === 'expand') {
    const adds = [
      '这一现象的形成有着多方面的原因，值得进一步深入分析。',
      '从实际情况来看，相关工作仍有较大的提升空间。',
      '因此，在后续推进过程中应注重统筹兼顾、稳步实施。',
      '这也为今后的研究与实践提供了有益的参考。',
    ];
    let i = 0;
    return t.split('\n').map(p => {
      if (p.trim().length > 30 && !/^#{1,3}\s/.test(p)) return p + adds[i++ % adds.length];
      return p;
    }).join('\n');
  }
  if (mode === 'shrink') {
    return t.split('\n').map(p => {
      const l = p.trim();
      if (l.length <= 40 || /^#{1,3}\s/.test(l)) return p;
      const sents = l.split(/(?<=[。！？])/).filter(Boolean);
      if (sents.length > 1) return sents.slice(0, Math.max(1, Math.ceil(sents.length / 2))).join('');
      const clauses = l.split('，');
      return clauses.slice(0, Math.max(1, Math.ceil(clauses.length / 2))).join('，') + '。';
    }).join('\n');
  }
  return t;
}
const MODE_PROMPT = {
  fix: '只纠正错别字、标点和语病，不改变原意和结构，直接输出修改后的全文，不要解释。',
  polish: '适度润色：提升表达流畅度与书面感，保持原意、结构和篇幅，直接输出全文，不要解释。',
  rewrite: '深度改写：重组句式与表达，保持核心观点和信息不变，直接输出全文，不要解释。',
  reduce: '降重改写：大幅变换句式、用词和语序，降低与原文的重复率，保持原意，直接输出全文，不要解释。',
  expand: '扩写：在保持原意基础上补充论述、细节和衔接，篇幅约为原文1.5倍，直接输出全文，不要解释。',
  shrink: '缩写：保留核心信息，压缩到原文约一半篇幅，直接输出全文，不要解释。',
};
async function aiChat(ai, system, user) {
  const base = (ai.baseUrl || '').replace(/\/+$/, '');
  if (!base || !ai.apiKey) throw new Error('未配置联网接口');
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), 60000);
  try {
    const r = await fetch(base + '/chat/completions', {
      method: 'POST', signal: ctrl.signal,
      headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + ai.apiKey },
      body: JSON.stringify({ model: ai.model || 'deepseek-chat', messages: [{ role: 'system', content: system }, { role: 'user', content: user }], temperature: 0.7 }),
    });
    const data = await r.json().catch(() => ({}));
    if (!r.ok) {
      const msg = data?.error?.message || ('HTTP ' + r.status);
      if (r.status === 401 || r.status === 403) throw new Error('API Key 无效或无权限：' + msg);
      if (r.status === 404) throw new Error('接口地址或模型不存在：' + msg);
      if (r.status === 429) throw new Error('额度不足或请求过频：' + msg);
      throw new Error('联网请求失败：' + msg);
    }
    const content = data?.choices?.[0]?.message?.content;
    if (!content) throw new Error('联网返回格式异常');
    return content.trim();
  } catch (e) {
    if (e.name === 'AbortError') throw new Error('联网请求超时');
    throw e;
  } finally { clearTimeout(timer); }
}

/* ---------------- ZIP 读取（解析上传文件） ---------------- */
function unzipEntries(buf) {
  // 找 EOCD
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('不是有效的 Office 文件（zip 结构损坏）');
  const count = buf.readUInt16LE(eocd + 10);
  let off = buf.readUInt32LE(eocd + 16);
  const entries = {};
  for (let n = 0; n < count; n++) {
    if (buf.readUInt32LE(off) !== 0x02014b50) break;
    const method = buf.readUInt16LE(off + 10);
    const compSize = buf.readUInt32LE(off + 20);
    const nameLen = buf.readUInt16LE(off + 28);
    const extraLen = buf.readUInt16LE(off + 30);
    const commentLen = buf.readUInt16LE(off + 32);
    const localOff = buf.readUInt32LE(off + 42);
    const name = buf.toString('utf8', off + 46, off + 46 + nameLen);
    const lNameLen = buf.readUInt16LE(localOff + 26);
    const lExtraLen = buf.readUInt16LE(localOff + 28);
    const dataStart = localOff + 30 + lNameLen + lExtraLen;
    const comp = buf.subarray(dataStart, dataStart + compSize);
    try {
      entries[name] = method === 8 ? zlib.inflateRawSync(comp) : Buffer.from(comp);
    } catch { /* 跳过损坏条目 */ }
    off += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}
function xmlText(xml, tag) {
  const re = new RegExp('<' + tag + '(?:\\s[^>]*)?>([^<]*)</' + tag + '>', 'g');
  const out = []; let m;
  while ((m = re.exec(xml))) out.push(m[1]);
  return out;
}
const unesc = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
function parseUpload(filename, buf) {
  const ext = (filename.split('.').pop() || '').toLowerCase();
  if (ext === 'txt' || ext === 'md') {
    try { return { kind: 'word', text: new TextDecoder('utf-8', { fatal: true }).decode(buf) }; }
    catch { return { kind: 'word', text: new TextDecoder('gbk').decode(buf) }; }
  }
  if (ext === 'doc' || ext === 'xls' || ext === 'ppt')
    throw new Error('老格式 .' + ext + ' 不支持，请先另存为 .' + ext + 'x 再上传');
  if (ext === 'docx') {
    const e = unzipEntries(buf);
    const xml = e['word/document.xml']?.toString('utf8');
    if (!xml) throw new Error('docx 解析失败：找不到正文');
    const paras = xml.split(/<\/w:p>/).map(p => xmlText(p, 'w:t').map(unesc).join('')).filter(s => s.trim());
    if (!paras.length) throw new Error('docx 里没有读到文字');
    return { kind: 'word', text: paras.join('\n') };
  }
  if (ext === 'xlsx') {
    const e = unzipEntries(buf);
    const shared = e['xl/sharedStrings.xml'] ? xmlText(e['xl/sharedStrings.xml'].toString('utf8'), 't').map(unesc) : [];
    const sheetName = Object.keys(e).find(k => /^xl\/worksheets\/sheet1\.xml$/.test(k)) || Object.keys(e).find(k => /^xl\/worksheets\//.test(k));
    if (!sheetName) throw new Error('xlsx 解析失败：找不到工作表');
    const xml = e[sheetName].toString('utf8');
    const rows = [];
    for (const rowXml of xml.split(/<\/row>/)) {
      const cells = [];
      const cellRe = /<c\s([^>]*)>([\s\S]*?)<\/c>/g; let m;
      while ((m = cellRe.exec(rowXml))) {
        const inner = m[2];
        const cellType = (m[1].match(/t="(\w+)"/) || [])[1];
        const v = (inner.match(/<v>([^<]*)<\/v>/) || [])[1];
        const is = xmlText(inner, 't').map(unesc).join('');
        if (cellType === 's' && v !== undefined) cells.push(shared[+v] ?? '');
        else if (is) cells.push(is);
        else cells.push(v ?? '');
      }
      if (cells.some(c => String(c).trim())) rows.push(cells.join('\t'));
    }
    if (!rows.length) throw new Error('xlsx 里没有读到数据');
    return { kind: 'excel', text: rows.join('\n') };
  }
  if (ext === 'pptx') {
    const e = unzipEntries(buf);
    const slides = Object.keys(e).filter(k => /^ppt\/slides\/slide\d+\.xml$/.test(k))
      .sort((a, b) => (+a.match(/\d+/)[0]) - (+b.match(/\d+/)[0]));
    if (!slides.length) throw new Error('pptx 解析失败：找不到幻灯片');
    const out = slides.map((k, i) => {
      const texts = xmlText(e[k].toString('utf8'), 'a:t').map(unesc).filter(s => s.trim());
      return '## 第' + (i + 1) + '页 ' + (texts[0] || '') + '\n' + texts.slice(1).map(s => '- ' + s).join('\n');
    });
    return { kind: 'ppt', text: out.join('\n\n') };
  }
  if (ext === 'pdf') {
    const raw = buf.toString('latin1');
    const texts = [];
    const streamRe = /stream\r?\n([\s\S]*?)\r?\nendstream/g; let m;
    while ((m = streamRe.exec(raw))) {
      let content;
      try { content = zlib.inflateSync(Buffer.from(m[1], 'latin1')).toString('latin1'); }
      catch { content = m[1]; }
      const strRe = /\((?:\\.|[^()\\])*\)\s*Tj/g; let s;
      while ((s = strRe.exec(content))) texts.push(decodePdfStr(s[0].slice(1, s[0].lastIndexOf(')'))));
      const arrRe = /\[((?:\\.|[^[\]\\])*)\]\s*TJ/g;
      while ((s = arrRe.exec(content))) {
        const parts = s[1].match(/\((?:\\.|[^()\\])*\)/g) || [];
        texts.push(parts.map(p => decodePdfStr(p.slice(1, -1))).join(''));
      }
      const hexRe = /<([0-9A-Fa-f\s]+)>\s*Tj/g;
      while ((s = hexRe.exec(content))) texts.push(decodePdfHex(s[1].replace(/\s/g, '')));
    }
    const text = texts.join('\n').replace(/\n{3,}/g, '\n\n').trim();
    const meaningful = (text.match(/[\u4e00-\u9fa5a-zA-Z0-9，。；：！？、,.!?;:()（）%]/g) || []).length;
    if (text.length < 10 || meaningful / Math.max(1, text.length) < 0.5)
      throw new Error('PDF 没读到可用文字，可能是扫描版或特殊编码 PDF，请换可复制文字的版本或粘贴原文');
    return { kind: 'word', text };
  }
  throw new Error('不支持的文件类型 .' + ext + '，请上传 docx/pdf/xlsx/pptx/txt');
}
function decodePdfStr(s) {
  return s.replace(/\\n/g, '\n').replace(/\\r/g, '').replace(/\\([()\\])/g, '$1')
    .replace(/\\(\d{1,3})/g, (_, o) => String.fromCharCode(parseInt(o, 8)));
}
function decodePdfHex(h) {
  const b = Buffer.from(h.length % 2 ? h + '0' : h, 'hex');
  if (b.length >= 2 && b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(b.subarray(2));
  // 尝试 UTF-16BE（中文 PDF 常见）
  if (b.length % 2 === 0 && b.length > 2) {
    const t = new TextDecoder('utf-16be').decode(b);
    if (/[\u4e00-\u9fa5]/.test(t)) return t;
  }
  return b.toString('latin1');
}

/* ---------------- PNG 图表（手写绘制+编码） ---------------- */
const CRC_TABLE = (() => {
  const t = new Int32Array(256);
  for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c; }
  return t;
})();
function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}
function pngChunk(type, data) {
  const len = Buffer.alloc(4); len.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type), data]);
  const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(td));
  return Buffer.concat([len, td, crc]);
}
const CHART_COLORS = [[79, 129, 189], [192, 80, 77], [155, 187, 89], [128, 100, 162], [75, 172, 198], [247, 150, 70], [44, 74, 124], [149, 55, 53]];
function chartPNG(labels, values, type) {
  const W = 880, H = 520;
  const px = new Uint8Array(W * H * 3).fill(255);
  const set = (x, y, c) => { if (x >= 0 && x < W && y >= 0 && y < H) { const i = (y * W + x) * 3; px[i] = c[0]; px[i + 1] = c[1]; px[i + 2] = c[2]; } };
  const rect = (x0, y0, x1, y1, c) => { for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) set(x, y, c); };
  const line = (x0, y0, x1, y1, c, w = 3) => {
    const steps = Math.max(Math.abs(x1 - x0), Math.abs(y1 - y0), 1);
    for (let i = 0; i <= steps; i++) {
      const x = Math.round(x0 + (x1 - x0) * i / steps), y = Math.round(y0 + (y1 - y0) * i / steps);
      rect(x - (w >> 1), y - (w >> 1), x + (w >> 1) + 1, y + (w >> 1) + 1, c);
    }
  };
  const nums = values.map(v => Number(v) || 0);
  if (type === 'pie') {
    const total = nums.reduce((a, b) => a + Math.abs(b), 0) || 1;
    const cx = W / 2, cy = H / 2, R = 210;
    let start = -Math.PI / 2;
    const slices = nums.map((v, i) => { const a = Math.abs(v) / total * Math.PI * 2; const s = { start, end: start + a, c: CHART_COLORS[i % 8] }; start += a; return s; });
    for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) {
      const dx = x - cx, dy = y - cy;
      if (dx * dx + dy * dy > R * R) continue;
      let ang = Math.atan2(dy, dx); if (ang < -Math.PI / 2) ang += Math.PI * 2;
      const s = slices.find(s => ang >= s.start && ang < s.end) || slices[slices.length - 1];
      if (s) set(x, y, s.c);
    }
  } else {
    const L = 80, Rr = W - 40, T = 40, B = H - 70;
    const max = Math.max(...nums, 1) * 1.15, min = Math.min(0, ...nums);
    const yOf = v => Math.round(B - (v - min) / (max - min) * (B - T));
    for (let g = 0; g <= 4; g++) { const y = T + (B - T) * g / 4; line(L, y, Rr, y, [220, 220, 220], 1); }
    line(L, yOf(0), Rr, yOf(0), [120, 120, 120], 2);
    line(L, T, L, B, [120, 120, 120], 2);
    const n = Math.max(nums.length, 1), slot = (Rr - L) / n;
    if (type === 'line') {
      const pts = nums.map((v, i) => [Math.round(L + slot * (i + 0.5)), yOf(v)]);
      for (let i = 1; i < pts.length; i++) line(pts[i - 1][0], pts[i - 1][1], pts[i][0], pts[i][1], CHART_COLORS[0], 4);
      for (const [x, y] of pts) rect(x - 6, y - 6, x + 6, y + 6, CHART_COLORS[1]);
    } else {
      nums.forEach((v, i) => {
        const bw = Math.min(90, slot * 0.6);
        const x0 = Math.round(L + slot * i + (slot - bw) / 2);
        rect(x0, Math.min(yOf(v), yOf(0)), x0 + bw, Math.max(yOf(v), yOf(0)), CHART_COLORS[i % 8]);
      });
    }
  }
  // PNG 编码
  const raw = Buffer.alloc(H * (1 + W * 3));
  for (let y = 0; y < H; y++) { raw[y * (1 + W * 3)] = 0; Buffer.from(px.buffer, y * W * 3, W * 3).copy(raw, y * (1 + W * 3) + 1); }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(W, 0); ihdr.writeUInt32BE(H, 4); ihdr[8] = 8; ihdr[9] = 2;
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    pngChunk('IHDR', ihdr), pngChunk('IDAT', zlib.deflateSync(raw)), pngChunk('IEND', Buffer.alloc(0)),
  ]);
}

/* ---------------- 文件生成 ---------------- */
async function genWord({ title, content, format = {}, references = [], chart = null }) {
  const f = Object.assign({ font: '宋体', size: 12, titleSize: 18, lineSpacing: 1.5, margin: 2.54, header: '', pageNumber: true, firstIndent: true }, format);
  const cm = v => Math.round(Number(v) * 567);
  const children = [];
  if (title) children.push(new Paragraph({
    alignment: AlignmentType.CENTER, spacing: { after: 360, line: 360 },
    children: [new TextRun({ text: title, bold: true, size: f.titleSize * 2, font: { name: f.font, eastAsia: f.font } })],
  }));
  for (const rawLine of String(content || '').split('\n')) {
    const line = rawLine.trim();
    if (!line) continue;
    const h = line.match(/^(#{1,3})\s+(.*)/);
    if (h) {
      const lvl = h[1].length;
      children.push(new Paragraph({
        spacing: { before: 240, after: 120, line: Math.round(f.lineSpacing * 240) },
        children: [new TextRun({ text: h[2], bold: true, size: (f.size + (3 - lvl) * 2) * 2, font: { name: '黑体', eastAsia: '黑体' } })],
      }));
    } else {
      children.push(new Paragraph({
        alignment: AlignmentType.JUSTIFY,
        spacing: { line: Math.round(f.lineSpacing * 240) },
        indent: f.firstIndent ? { firstLine: Math.round(f.size * 2 * 20) } : undefined,
        children: [new TextRun({ text: line, size: f.size * 2, font: { name: f.font, eastAsia: f.font } })],
      }));
    }
  }
  if (chart && chart.labels?.length) {
    const { ImageRun } = require('docx');
    children.push(new Paragraph({
      alignment: AlignmentType.CENTER, spacing: { before: 240 },
      children: [new ImageRun({ data: chartPNG(chart.labels, chart.values, chart.type || 'bar'), transformation: { width: 560, height: 331 } })],
    }));
    if (chart.title) children.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: chart.title, size: 21, font: { name: f.font, eastAsia: f.font } })],
    }));
  }
  if (references.length) {
    children.push(new Paragraph({
      spacing: { before: 360, after: 120 },
      children: [new TextRun({ text: '参考文献', bold: true, size: (f.size + 2) * 2, font: { name: '黑体', eastAsia: '黑体' } })],
    }));
    for (const r of references) children.push(new Paragraph({
      spacing: { line: 360 }, indent: { hanging: 480 },
      children: [new TextRun({ text: r, size: 21, font: { name: f.font, eastAsia: f.font } })],
    }));
  }
  const doc = new Document({
    sections: [{
      properties: { page: { margin: { top: cm(f.margin), bottom: cm(f.margin), left: cm(f.margin), right: cm(f.margin) } } },
      headers: f.header ? { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: f.header, size: 18, font: { name: f.font, eastAsia: f.font } })] })] }) } : undefined,
      footers: f.pageNumber ? { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], size: 18 })] })] }) } : undefined,
      children,
    }],
  });
  return Packer.toBuffer(doc);
}
function colLetter(n) { let s = ''; n++; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
async function genExcel({ title, rows, summary = false, chart = null }) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  const data = (rows || []).map(r => r.map(c => {
    const s = String(c ?? '').trim();
    if (s.startsWith('=')) return { formula: s.slice(1) };
    if (s !== '' && !isNaN(Number(s))) return Number(s);
    return s;
  }));
  const colCount = Math.max(1, ...data.map(r => r.length));
  let startRow = 1;
  if (title) {
    ws.mergeCells(1, 1, 1, colCount);
    const c = ws.getCell(1, 1); c.value = title;
    c.font = { bold: true, size: 14, name: '宋体' }; c.alignment = { horizontal: 'center' };
    ws.getRow(1).height = 26; startRow = 2;
  }
  data.forEach((r, i) => {
    const row = ws.getRow(startRow + i);
    r.forEach((v, j) => { row.getCell(j + 1).value = v; });
    if (i === 0) row.eachCell(c => {
      c.font = { bold: true, name: '宋体', color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4F81BD' } };
      c.alignment = { horizontal: 'center' };
    });
  });
  if (summary && data.length > 1) {
    const firstData = startRow + 1, lastData = startRow + data.length - 1;
    [['合计', 'SUM'], ['平均', 'AVERAGE']].forEach(([label, fn], k) => {
      const row = ws.getRow(lastData + 1 + k);
      row.getCell(1).value = label; row.getCell(1).font = { bold: true };
      for (let j = 1; j < colCount; j++) {
        const numeric = data.slice(1).some(r => typeof r[j] === 'number');
        if (numeric) row.getCell(j + 1).value = { formula: `${fn}(${colLetter(j)}${firstData}:${colLetter(j)}${lastData})` };
      }
    });
  }
  for (let j = 0; j < colCount; j++) {
    const maxLen = Math.max(10, ...data.map(r => String(r[j] ?? '').length * 2));
    ws.getColumn(j + 1).width = Math.min(36, maxLen);
  }
  ws.views = [{ state: 'frozen', ySplit: startRow }];
  if (data.length) ws.autoFilter = { from: { row: startRow, column: 1 }, to: { row: startRow + data.length - 1, column: colCount } };
  if (chart && chart.labels?.length) {
    const imgId = wb.addImage({ buffer: chartPNG(chart.labels, chart.values, chart.type || 'bar'), extension: 'png' });
    ws.addImage(imgId, { tl: { col: 0, row: startRow + data.length + (summary ? 3 : 1) }, ext: { width: 660, height: 390 } });
  }
  return Buffer.from(await wb.xlsx.writeBuffer());
}
const PPT_STYLES = {
  blue: { bg: '1F3864', accent: '4F81BD', text: '262626' },
  green: { bg: '274E13', accent: '6AA84F', text: '262626' },
  orange: { bg: '7B2D0E', accent: 'E69138', text: '262626' },
  dark: { bg: '1A1A2E', accent: 'E94560', text: '262626' },
  light: { bg: 'F2F2F2', accent: '4F81BD', text: '262626' },
};
async function genPpt({ title, slides, style = 'blue' }) {
  const st = PPT_STYLES[style] || PPT_STYLES.blue;
  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: 'W16x9', width: 13.33, height: 7.5 });
  pptx.layout = 'W16x9';
  const cover = pptx.addSlide();
  cover.background = { color: st.bg };
  cover.addText(title || '演示文稿', { x: 0.8, y: 2.6, w: 11.7, h: 1.6, fontSize: 40, bold: true, color: st.bg === 'F2F2F2' ? '1F3864' : 'FFFFFF', align: 'center', fontFace: 'Microsoft YaHei' });
  cover.addShape('rect', { x: 5.9, y: 4.4, w: 1.5, h: 0.08, fill: { color: st.accent } });
  (slides || []).forEach((s, i) => {
    const slide = pptx.addSlide();
    slide.background = { color: 'FFFFFF' };
    slide.addShape('rect', { x: 0, y: 0, w: 13.33, h: 1.15, fill: { color: st.bg } });
    slide.addText(s.title || ('第' + (i + 1) + '页'), { x: 0.6, y: 0.18, w: 11.5, h: 0.8, fontSize: 28, bold: true, color: st.bg === 'F2F2F2' ? '1F3864' : 'FFFFFF', fontFace: 'Microsoft YaHei' });
    const bullets = (s.bullets || []).filter(Boolean);
    if (bullets.length) slide.addText(bullets.map(b => ({ text: b, options: { bullet: { code: '2022' }, breakLine: true, paraSpaceAfter: 14 } })),
      { x: 0.9, y: 1.7, w: 11.5, h: 5.2, fontSize: 21, color: st.text, fontFace: 'Microsoft YaHei', valign: 'top' });
    slide.addText(String(i + 2), { x: 12.4, y: 6.95, w: 0.6, h: 0.35, fontSize: 12, color: '999999', align: 'right' });
    if (s.notes) slide.addNotes(s.notes);
  });
  return Buffer.from(await pptx.write({ outputType: 'nodebuffer' }));
}

/* ---------------- 参考文献 GB/T 7714 ---------------- */
function formatRefs(entries) {
  return entries.map((e, i) => {
    const n = '[' + (i + 1) + '] ';
    const author = e.author || '待补充作者';
    const title = e.title || '待补充题名';
    const year = e.year || '待补充年份';
    switch (e.type) {
      case 'journal': return `${n}${author}. ${title}[J]. ${e.source || '待补充刊名'}, ${year}${e.volume ? ', ' + e.volume : ''}${e.pages ? ': ' + e.pages : ''}.`;
      case 'thesis': return `${n}${author}. ${title}[D]. ${e.source || '待补充学校'}, ${year}.`;
      case 'web': return `${n}${author}. ${title}[EB/OL]. ${e.url || '待补充链接'}, ${year}.`;
      default: return `${n}${author}. ${title}[M]. ${e.place || '待补充出版地'}: ${e.source || '待补充出版社'}, ${year}.`;
    }
  });
}

/* ---------------- 结构/大纲生成（离线） ---------------- */
function excelStructure(desc) {
  const d = String(desc || '');
  const pick = (kw, headers) => kw.some(k => d.includes(k)) ? headers : null;
  const headers =
    pick(['成绩', '分数', '考试'], ['学号', '姓名', '语文', '数学', '英语', '总分', '平均分']) ||
    pick(['考勤', '签到', '出勤'], ['日期', '姓名', '状态', '备注']) ||
    pick(['预算', '费用', '支出', '账'], ['日期', '项目', '类别', '金额', '备注']) ||
    pick(['名单', '人员', '成员'], ['序号', '姓名', '学院', '专业', '电话', '备注']) ||
    pick(['库存', '物品', '物资'], ['编号', '物品名称', '数量', '单价', '总价', '备注']) ||
    ['序号', '项目', '内容', '数量', '备注'];
  const rows = [headers];
  for (let i = 0; i < 5; i++) {
    const r = headers.map(() => '');
    if (headers.includes('总分')) {
      const rowNum = i + 2; // 含表头行（无标题时）
      const first = headers.indexOf('语文'), last = headers.indexOf('英语');
      r[headers.indexOf('总分')] = `=SUM(${colLetter(first)}${rowNum}:${colLetter(last)}${rowNum})`;
      r[headers.indexOf('平均分')] = `=AVERAGE(${colLetter(first)}${rowNum}:${colLetter(last)}${rowNum})`;
    }
    if (headers.includes('总价')) {
      const rowNum = i + 2;
      r[headers.indexOf('总价')] = `=${colLetter(headers.indexOf('数量'))}${rowNum}*${colLetter(headers.indexOf('单价'))}${rowNum}`;
    }
    rows.push(r);
  }
  return rows;
}
function pptOutline(topic, pages, material) {
  const sections = ['背景与现状', '核心内容', '关键分析', '案例与实践', '问题与对策', '总结与展望'];
  const slides = [];
  const n = Math.max(1, Math.min(30, pages || 6));
  const matLines = String(material || '').split('\n').map(s => s.trim()).filter(Boolean);
  for (let i = 0; i < n; i++) {
    const title = i === 0 ? topic + '概述' : sections[Math.min(sections.length - 1, Math.floor(i / Math.max(1, n - 1) * sections.length))] ;
    const bullets = matLines.length
      ? matLines.slice(i * 3, i * 3 + 3).map(s => s.replace(/^[-·•]\s*/, ''))
      : ['围绕「' + topic + '」展开本部分内容（请补充要点）', '关键数据/事例（请补充）', '小结（请补充）'];
    while (bullets.length < 3) bullets.push('补充要点（请填写）');
    slides.push({ title: title === topic + '概述' ? title : title, bullets, notes: '讲解提示：结合「' + topic + '」说明本页要点。' });
  }
  return slides;
}
function wordToPpt(text) {
  const lines = String(text || '').split('\n').map(s => s.trim()).filter(Boolean);
  const slides = []; let cur = null;
  for (const line of lines) {
    const h = line.match(/^#{1,3}\s+(.*)/) || line.match(/^[一二三四五六七八九十]+[、.．]\s*(.{2,30})$/);
    if (h) { cur = { title: h[1], bullets: [] }; slides.push(cur); }
    else {
      if (!cur) { cur = { title: line.slice(0, 24), bullets: [] }; slides.push(cur); continue; }
      const sents = line.split(/(?<=[。！？；])/).map(s => s.trim()).filter(s => s.length > 2);
      for (const s of sents.slice(0, 4)) if (cur.bullets.length < 6) cur.bullets.push(s.length > 60 ? s.slice(0, 60) + '…' : s);
    }
  }
  return slides.filter(s => s.title).slice(0, 30);
}

/* ---------------- 路由 ---------------- */
const server = http.createServer(async (req, res) => {
  try {
    const url = new URL(req.url, 'http://x');
    if (req.method === 'GET' && (url.pathname === '/' || url.pathname === '/index.html')) {
      const html = fs.readFileSync(INDEX);
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      return res.end(html);
    }
    if (req.method === 'GET' && url.pathname === '/health') return sendJSON(res, 200, { ok: true, app: 'DocGo' });
    if (req.method !== 'POST') return sendJSON(res, 404, { error: 'not found' });
    const body = await readJSON(req);
    switch (url.pathname) {
      case '/api/polish': {
        const mode = body.mode || 'polish';
        if (!String(body.text || '').trim()) return sendJSON(res, 400, { error: '原文为空' });
        if (body.ai?.apiKey) {
          try {
            const out = await aiChat(body.ai, '你是一名中文文档编辑。' + (MODE_PROMPT[mode] || MODE_PROMPT.polish), body.text);
            return sendJSON(res, 200, { text: out, source: 'ai' });
          } catch (e) { return sendJSON(res, 502, { error: e.message }); }
        }
        return sendJSON(res, 200, { text: offlinePolish(body.text, mode), source: 'offline', note: '离线规则处理，效果有限；填 API Key 可联网润色' });
      }
      case '/api/ai-test': {
        try { await aiChat(body.ai || {}, '回复 OK', 'ping'); return sendJSON(res, 200, { ok: true }); }
        catch (e) { return sendJSON(res, 502, { error: e.message }); }
      }
      case '/api/parse': {
        const buf = Buffer.from(body.dataBase64 || '', 'base64');
        if (!buf.length) return sendJSON(res, 400, { error: '文件为空' });
        try { return sendJSON(res, 200, parseUpload(body.filename || 'file.txt', buf)); }
        catch (e) { return sendJSON(res, 422, { error: e.message }); }
      }
      case '/api/references':
        return sendJSON(res, 200, { refs: formatRefs(body.entries || []) });
      case '/api/excel-structure': {
        if (body.ai?.apiKey) {
          try {
            const out = await aiChat(body.ai, '根据需求生成 Excel 表格结构，只输出 JSON 数组（第一行表头，后面5行空数据，公式以=开头），不要解释。', body.desc || '');
            const rows = JSON.parse(out.replace(/```json|```/g, '').trim());
            return sendJSON(res, 200, { rows, source: 'ai' });
          } catch (e) { /* 回退离线 */ }
        }
        return sendJSON(res, 200, { rows: excelStructure(body.desc), source: 'offline' });
      }
      case '/api/ppt-outline': {
        if (body.ai?.apiKey) {
          try {
            const out = await aiChat(body.ai, '生成 PPT 大纲，只输出 JSON 数组，每项 {"title":"","bullets":[""],"notes":""}，不要解释。',
              `主题：${body.topic}\n页数：${body.pages || 6}\n补充材料：${body.material || '无'}`);
            const slides = JSON.parse(out.replace(/```json|```/g, '').trim());
            return sendJSON(res, 200, { slides, source: 'ai' });
          } catch (e) { /* 回退离线 */ }
        }
        return sendJSON(res, 200, { slides: pptOutline(body.topic || '未命名主题', body.pages, body.material), source: 'offline' });
      }
      case '/api/word-to-ppt':
        return sendJSON(res, 200, { slides: wordToPpt(body.text) });
      case '/api/generate/word': {
        const buf = await genWord(body);
        res.writeHead(200, { 'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'Content-Disposition': 'attachment; filename="docgo.docx"', 'Content-Length': buf.length });
        return res.end(buf);
      }
      case '/api/generate/excel': {
        const buf = await genExcel(body);
        res.writeHead(200, { 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'Content-Disposition': 'attachment; filename="docgo.xlsx"', 'Content-Length': buf.length });
        return res.end(buf);
      }
      case '/api/generate/ppt': {
        const buf = await genPpt(body);
        res.writeHead(200, { 'Content-Type': 'application/vnd.openxmlformats-officedocument.presentationml.presentation', 'Content-Disposition': 'attachment; filename="docgo.pptx"', 'Content-Length': buf.length });
        return res.end(buf);
      }
      default: return sendJSON(res, 404, { error: 'not found' });
    }
  } catch (e) {
    sendJSON(res, 500, { error: e.message || '服务器错误' });
  }
});
server.listen(PORT, () => console.log('DocGo running on port ' + PORT));
