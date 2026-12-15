// 將範本整理後內嵌到 index.html。
// 用法：node 開發/封裝範本.js
// 1. 讀取 xlsx（ZIP），移除作者、本機路徑等個人資訊和計算鏈，畫面捲回 A1。
// 2. 將整理後的範本寫回同一檔案（不壓縮 ZIP）。
// 3. 以 base64 取代 index.html 內標記之間的內容：
//    範本/黏貼憑證用紙單_空白範本.xlsx → /*TEMPLATE_START*/ ... /*TEMPLATE_END*/
//    範本/結算明細表_空白範本.xlsx     → /*SETTLE_TEMPLATE_START*/ ... /*SETTLE_TEMPLATE_END*/（範例列 5–12 會清空）
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');

const root = path.join(__dirname, '..');
const htmlPath = path.join(root, 'index.html');

function readZip(buf) {
  let eocd = buf.length - 22;
  while (eocd >= 0 && buf.readUInt32LE(eocd) !== 0x06054b50) eocd--;
  if (eocd < 0) throw new Error('不是有效的 ZIP 檔');
  const count = buf.readUInt16LE(eocd + 10);
  let p = buf.readUInt32LE(eocd + 16);
  const files = {};
  for (let i = 0; i < count; i++) {
    const method = buf.readUInt16LE(p + 10);
    const csize = buf.readUInt32LE(p + 20);
    const nlen = buf.readUInt16LE(p + 28), elen = buf.readUInt16LE(p + 30), clen = buf.readUInt16LE(p + 32);
    const local = buf.readUInt32LE(p + 42);
    const name = buf.slice(p + 46, p + 46 + nlen).toString('utf8');
    const lnlen = buf.readUInt16LE(local + 26), lelen = buf.readUInt16LE(local + 28);
    const data = buf.slice(local + 30 + lnlen + lelen, local + 30 + lnlen + lelen + csize);
    files[name] = method === 0 ? data : zlib.inflateRawSync(data);
    p += 46 + nlen + elen + clen;
  }
  return files;
}

function crc32(data) {
  let crc = 0xffffffff;
  for (const byte of data) { crc ^= byte; for (let k = 0; k < 8; k++) crc = (crc >>> 1) ^ ((crc & 1) ? 0xedb88320 : 0); }
  return (crc ^ 0xffffffff) >>> 0;
}

function writeZip(files) {
  const parts = [], dir = []; let offset = 0;
  for (const [name, data] of Object.entries(files)) {
    const n = Buffer.from(name, 'utf8'), crc = crc32(data);
    const h = Buffer.alloc(30); h.writeUInt32LE(0x04034b50, 0); h.writeUInt16LE(20, 4); h.writeUInt16LE(0x0800, 6); h.writeUInt16LE(33, 12);
    h.writeUInt32LE(crc, 14); h.writeUInt32LE(data.length, 18); h.writeUInt32LE(data.length, 22); h.writeUInt16LE(n.length, 26);
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(20, 4); c.writeUInt16LE(20, 6); c.writeUInt16LE(0x0800, 8); c.writeUInt16LE(33, 14);
    c.writeUInt32LE(crc, 16); c.writeUInt32LE(data.length, 20); c.writeUInt32LE(data.length, 24); c.writeUInt16LE(n.length, 28); c.writeUInt32LE(offset, 42);
    parts.push(h, n, data); dir.push(c, n); offset += 30 + n.length + data.length;
  }
  const size = dir.reduce((s, b) => s + b.length, 0), e = Buffer.alloc(22);
  e.writeUInt32LE(0x06054b50, 0); e.writeUInt16LE(dir.length / 2, 8); e.writeUInt16LE(dir.length / 2, 10); e.writeUInt32LE(size, 12); e.writeUInt32LE(offset, 16);
  return Buffer.concat([...parts, ...dir, e]);
}

// 結算明細表範本第 5–12 列是範例資料：清掉數值，只留格式；公式的快取值也清掉
const blankSampleRows = s => s
  .replace(/<row r="(\d+)"[^>]*>[\s\S]*?<\/row>/g, (row, r) => +r >= 5 && +r <= 12
    ? row.replace(/<c r="([A-Z]+\d+)"( s="\d+")[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g, '<c r="$1"$2/>') : row)
  .replace(/(<f>[^<]*<\/f>)<v>[^<]*<\/v>/g, '$1');

function pack(xlsxName, marker, sheetEdit = s => s) {
  const xlsxPath = path.join(root, '範本', xlsxName);
  const files = readZip(fs.readFileSync(xlsxPath));
  const edit = (name, fn) => { files[name] = Buffer.from(fn(files[name].toString('utf8')), 'utf8'); };

  edit('docProps/core.xml', s => s
    .replace(/<dc:creator>[^<]*<\/dc:creator>/, '<dc:creator></dc:creator>')
    .replace(/<cp:lastModifiedBy>[^<]*<\/cp:lastModifiedBy>/, '<cp:lastModifiedBy></cp:lastModifiedBy>')
    .replace(/<cp:lastPrinted>[^<]*<\/cp:lastPrinted>/, ''));
  edit('xl/workbook.xml', s => s
    .replace(/<mc:AlternateContent[\s\S]*?<\/mc:AlternateContent>/, '')
    .replace(/<xr:revisionPtr[^>]*\/>/, ''));
  edit('xl/worksheets/sheet1.xml', s => sheetEdit(s
    .replace(/<sheetView [^>]*>/, '<sheetView showGridLines="0" tabSelected="1" workbookViewId="0">')
    .replace(/<selection [^>]*\/>/, '<selection activeCell="A1" sqref="A1"/>')));
  // 計算鏈：產生時會改列數，舊的計算鏈會讓 Excel 報錯，拿掉（開檔時重算）
  if (files['xl/calcChain.xml']) {
    delete files['xl/calcChain.xml'];
    edit('[Content_Types].xml', s => s.replace(/<Override PartName="\/xl\/calcChain\.xml"[^>]*\/>/, ''));
    edit('xl/_rels/workbook.xml.rels', s => s.replace(/<Relationship [^>]*Target="calcChain\.xml"[^>]*\/>/, ''));
  }

  for (const [name, data] of Object.entries(files)) {
    if (/\.xml$|\.rels$/.test(name) && /Administrator|scratchpad|哲維|\\Users\\/.test(data.toString('utf8'))) {
      throw new Error(xlsxName + ' 仍含個人資訊：' + name);
    }
  }

  fs.writeFileSync(xlsxPath, writeZip(files));

  const map = {};
  for (const [name, data] of Object.entries(files)) map[name] = data.toString('base64');
  const html = fs.readFileSync(htmlPath, 'utf8');
  const start = `/*${marker}_START*/`, end = `/*${marker}_END*/`;
  const i = html.indexOf(start), j = html.indexOf(end);
  if (i < 0 || j < 0) throw new Error('index.html 找不到範本標記 ' + marker);
  fs.writeFileSync(htmlPath, html.slice(0, i + start.length) + JSON.stringify(map) + html.slice(j));
  console.log(`已內嵌 ${xlsxName}：${Object.keys(map).length} 個檔案`);
}

pack('黏貼憑證用紙單_空白範本.xlsx', 'TEMPLATE');
pack('結算明細表_空白範本.xlsx', 'SETTLE_TEMPLATE', blankSampleRows);
