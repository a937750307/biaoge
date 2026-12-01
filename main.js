// main.js
// 由 index.html 拆分出的全部 JS 逻辑

// 字体切换功能，默认黑体
function changeFont() {
  const font = document.getElementById('fontSelector').value;
  document.querySelector('.container').style.fontFamily = font + ',sans-serif';
  // 预览区slip也同步字体
  document.getElementById('slipWrap').style.fontFamily = font + ',sans-serif';
}
// 页面加载时默认宋体
window.addEventListener('DOMContentLoaded', function() {
  document.querySelector('.container').style.fontFamily = 'SimSun,sans-serif';
  document.getElementById('slipWrap').style.fontFamily = 'SimSun,sans-serif';
});
// 设置“年月”默认值为上一个月
(function setDefaultMonth() {
  const dateInput = document.getElementById('customDate');
  if (dateInput) {
    const now = new Date();
    let year = now.getFullYear();
    let month = now.getMonth(); // 0-11, 上一个月
    if (month === 0) {
      year--;
      month = 12;
    }
    const val = year + '年' + (month < 10 ? '0' : '') + month + '月';
    dateInput.value = val;
  }
})();
let tableData = [];
let tableHeader = [];
let filteredData = [];
let fileName = '';
let merges = [];
// Excel 中嵌入的图片: [{ r, c, src }]，r/c 为 0-based 行列索引
let cellImages = [];
// tableData / filteredData 对应的原始 json 行号（用于搜索后定位图片）
let tableDataIndices = [];
let filteredIndices = [];

// 展开/收起原始表格
function toggleTable() {
  const tableDiv = document.getElementById('tableWrap');
  const btn = document.getElementById('toggleTableBtn');
  if (tableDiv.style.display === 'none') {
    tableDiv.style.display = '';
    btn.textContent = '收起原始表格';
  } else {
    tableDiv.style.display = 'none';
    btn.textContent = '展开原始表格';
  }
}
// 上传/拖拽
const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('fileInput');
// 只保留按钮的点击事件，去除整个区域的点击事件，避免弹窗两次
uploadArea.addEventListener('dragover', e => { e.preventDefault(); uploadArea.classList.add('dragover'); });
uploadArea.addEventListener('dragleave', e => { e.preventDefault(); uploadArea.classList.remove('dragover'); });
uploadArea.addEventListener('drop', e => {
  e.preventDefault();
  uploadArea.classList.remove('dragover');
  handleFile(e.dataTransfer.files[0]);
});
fileInput.addEventListener('change', e => {
  handleFile(e.target.files[0]);
  // 解决连续上传同一文件不触发change的问题
  fileInput.value = '';
});

// ======= Excel 图片解析 =======
// 规范化 zip 内部路径（处理 ../ 和开头 /）
function normalizeZipPath(p) {
  if (!p) return '';
  p = p.replace(/\\/g, '/');
  if (p.charAt(0) === '/') return p.substring(1);
  const parts = p.split('/');
  const res = [];
  for (const part of parts) {
    if (part === '..') { res.pop(); }
    else if (part && part !== '.') res.push(part);
  }
  return res.join('/');
}

// 从 zip 包中解压出 XML 文本
async function readZipText(zip, path) {
  const f = zip.file(path);
  return f ? await f.async('string') : null;
}

// 解析 xlsx 中的图片，提取图片 base64 和锚点行列
async function extractImagesFromXlsx(arrayBuffer) {
  cellImages = [];
  if (!arrayBuffer || typeof JSZip === 'undefined') return;
  try {
    const zip = await JSZip.loadAsync(arrayBuffer);

    // 1. 找 sheet1 关联的 drawing 文件
    let drawingPath = null;
    const sheetRelXml = await readZipText(zip, 'xl/worksheets/_rels/sheet1.xml.rels');
    if (sheetRelXml) {
      const doc = new DOMParser().parseFromString(sheetRelXml, 'application/xml');
      const rels = doc.getElementsByTagName('Relationship');
      for (let i = 0; i < rels.length; i++) {
        const type = rels[i].getAttribute('Type') || '';
        if (type.indexOf('/drawing') > -1) {
          const target = rels[i].getAttribute('Target') || '';
          drawingPath = normalizeZipPath('xl/worksheets/' + target);
          break;
        }
      }
    }
    // 兜底：直接找第一个 drawing
    if (!drawingPath) {
      const found = Object.keys(zip.files).filter(n => /^xl\/drawings\/drawing\d+\.xml$/.test(n));
      if (found.length) drawingPath = found[0];
    }
    if (!drawingPath || !zip.file(drawingPath)) return;

    // 2. 解析 drawing 的 rels：rId -> media 路径
    const relMap = {};
    const relDir = drawingPath.replace(/[^/]+$/, '_rels/');
    const relFile = relDir + drawingPath.split('/').pop() + '.rels';
    const drawingRelXml = await readZipText(zip, relFile);
    if (drawingRelXml) {
      const doc = new DOMParser().parseFromString(drawingRelXml, 'application/xml');
      const rels = doc.getElementsByTagName('Relationship');
      for (let i = 0; i < rels.length; i++) {
        const id = rels[i].getAttribute('Id');
        const type = rels[i].getAttribute('Type') || '';
        const target = rels[i].getAttribute('Target') || '';
        if (type.indexOf('/image') > -1 || /\.(png|jpe?g|gif|bmp|webp|emf|wmf)$/i.test(target)) {
          relMap[id] = normalizeZipPath('xl/drawings/' + target);
        }
      }
    }

    // 3. 解析 drawing XML 中的锚点
    const drawingXml = await readZipText(zip, drawingPath);
    if (!drawingXml) return;
    const doc = new DOMParser().parseFromString(drawingXml, 'application/xml');

    // 收集所有锚点节点（兼容有无 xdr: 前缀）
    const anchors = [];
    ['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'].forEach(tag => {
      let nodes = doc.getElementsByTagName('xdr:' + tag);
      if (!nodes.length) nodes = doc.getElementsByTagName(tag);
      for (let i = 0; i < nodes.length; i++) anchors.push(nodes[i]);
    });

    for (const anchor of anchors) {
      // 取起始单元格 from
      let from = anchor.getElementsByTagName('xdr:from')[0] || anchor.getElementsByTagName('from')[0];
      if (!from) continue;
      let colEl = from.getElementsByTagName('xdr:col')[0] || from.getElementsByTagName('col')[0];
      let rowEl = from.getElementsByTagName('xdr:row')[0] || from.getElementsByTagName('row')[0];
      if (!colEl || !rowEl) continue;
      const c = parseInt(colEl.textContent || colEl.text || '0', 10);
      const r = parseInt(rowEl.textContent || rowEl.text || '0', 10);
      if (isNaN(c) || isNaN(r)) continue;

      // 取图片的 r:embed
      let embed = null;
      let blips = anchor.getElementsByTagName('a:blip');
      if (!blips.length) blips = anchor.getElementsByTagName('blip');
      if (blips.length) {
        embed = blips[0].getAttribute('r:embed') || blips[0].getAttribute('embed');
      }
      if (!embed || !relMap[embed]) continue;

      const imgPath = relMap[embed];
      const imgFile = zip.file(imgPath);
      if (!imgFile) continue;
      const base64 = await imgFile.async('base64');
      const ext = (imgPath.split('.').pop() || 'png').toLowerCase();
      const mime = ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg'
        : ext === 'gif' ? 'image/gif'
        : ext === 'bmp' ? 'image/bmp'
        : ext === 'webp' ? 'image/webp'
        : 'image/png';
      cellImages.push({ r, c, src: 'data:' + mime + ';base64,' + base64 });
    }
  } catch (e) {
    console.error('解析 Excel 图片失败:', e);
  }
}

// 查找某单元格是否有图片
function findCellImage(r, c) {
  return cellImages.find(img => img.r === r && img.c === c);
}

// 生成单元格内容（有图片则显示图片，否则显示文本）
function cellContentHtml(val, r, c, imgClass) {
  const img = findCellImage(r, c);
  if (img) {
    return `<img class="${imgClass}" src="${img.src}" alt="" />`;
  }
  return val !== undefined && val !== null ? val : '';
}

function handleFile(file) {
  if (!file) return;
  fileName = file.name;
  // 自动将文件名（去扩展名）填入大标题，但可编辑
  const titleInput = document.getElementById('customTitle');
  if (titleInput) {
    const nameNoExt = file.name.replace(/\.[^.]+$/, '');
    titleInput.value = nameNoExt;
  }
  const reader = new FileReader();
  const isCsv = /\.csv$/i.test(file.name);
  reader.onload = async function(e) {
    let data = e.target.result;
    let sheet, json;
    if (isCsv) {
      cellImages = [];
      // 自动检测分隔符
      let delimiter = ',';
      if (data.indexOf(';') > -1 && (data.indexOf(';') < data.indexOf(',') || data.indexOf(',') === -1)) {
        delimiter = ';';
      } else if (data.indexOf('\t') > -1) {
        delimiter = '\t';
      }
      // 逐行分割为二维数组
      let lines = data.split(/\r?\n/).filter(line => line.trim() !== '');
      let aoa = lines.map(line => line.split(delimiter));
      sheet = XLSX.utils.aoa_to_sheet(aoa);
      json = aoa;
    } else {
      // xls/xlsx 用 ArrayBuffer（同时供 SheetJS 与 JSZip 使用）
      let workbook = XLSX.read(data, { type: 'array' });
      sheet = workbook.Sheets[workbook.SheetNames[0]];
      json = XLSX.utils.sheet_to_json(sheet, { header: 1, blankrows: false, raw: false });
      // 仅 .xlsx（zip 包）可能含图片；老 .xls 为二进制 OLE 格式，跳过
      if (/\.xlsx$/i.test(file.name)) {
        await extractImagesFromXlsx(data);
      } else {
        cellImages = [];
      }
    }
    if (!json || json.length === 0) return;
    window.lastJsonRaw = json; // 保存原始json用于多行表头
    tableHeader = json[0];
    // 自动忽略空白行，同时记录每个数据行在 json 中的原始行号（用于图片定位）
    const kept = [];
    for (let i = 1; i < json.length; i++) {
      const row = json[i];
      if (Array.isArray(row) && row.some(cell => cell !== undefined && String(cell).trim() !== '')) {
        kept.push({ row, index: i });
      }
    }
    tableData = kept.map(x => x.row);
    tableDataIndices = kept.map(x => x.index);
    filteredData = tableData;
    filteredIndices = tableDataIndices.slice();
    merges = (sheet['!merges'] || []).map(m => ({
      s: { r: m.s.r, c: m.s.c },
      e: { r: m.e.r, c: m.e.c }
    }));
    renderTable();
    document.getElementById('actionsBar').style.display = '';
    // 显示展开原始表格按钮
    var btnWrap = document.getElementById('toggleTableBtnWrap');
    if(btnWrap) btnWrap.style.display = '';
  };
  if (isCsv) {
    reader.readAsText(file, 'utf-8');
  } else {
    reader.readAsArrayBuffer(file);
  }
}

// 根据 merges 计算每个单元格的 skip 状态和起始单元格的 rowspan/colspan
function buildMergeInfo(rowCount, colCount) {
  const skip = Array.from({ length: rowCount }, () => Array(colCount).fill(false));
  const mergeMap = {};
  merges.forEach(m => {
    if (m.s.r >= rowCount || m.s.c >= colCount) return;
    const key = `${m.s.r},${m.s.c}`;
    let rowspan = Math.min(m.e.r, rowCount - 1) - m.s.r + 1;
    let colspan = m.e.c - m.s.c + 1;
    if (rowspan < 1 || colspan < 1) return;
    mergeMap[key] = { rowspan, colspan };
    for (let r = m.s.r; r <= Math.min(m.e.r, rowCount - 1); r++) {
      for (let c = m.s.c; c <= m.e.c; c++) {
        if (!(r === m.s.r && c === m.s.c)) {
          skip[r][c] = true;
        }
      }
    }
  });
  return { skip, mergeMap };
}

// 渲染表格
function renderTable() {
  // 原始表格区：严格还原用户上传的表格内容
  let raw = window.lastJsonRaw ? window.lastJsonRaw.slice() : [];
  if (raw.length === 0) return;

  // 计算最大列数
  let colCount = Math.max(
    ...raw.map(row => Array.isArray(row) ? row.length : 0)
  );

  // 补齐每一行
  raw = raw.map(row => {
    if (!Array.isArray(row)) row = [];
    if (row.length < colCount) return row.concat(Array(colCount - row.length).fill(''));
    return row;
  });

  // 去除末尾连续空白行
  let lastNotEmpty = raw.length - 1;
  for (; lastNotEmpty >= 0; lastNotEmpty--) {
    if (raw[lastNotEmpty].some(cell => cell !== undefined && String(cell).trim() !== '')) break;
  }
  let rowCount = lastNotEmpty + 1;
  raw = raw.slice(0, rowCount);

  // 表头行数：至少为设置值，且覆盖所有合并单元格
  const headerRowsInput = Math.max(1, parseInt(document.getElementById('customHeaderRows').value) || 1);
  const mergeMaxRow = merges.length > 0
    ? Math.max(...merges.map(m => Math.min(m.e.r, rowCount - 1)))
    : 0;
  const headerRows = Math.min(Math.max(headerRowsInput, mergeMaxRow + 1), rowCount);

  // 构建完整表格的合并信息
  const { skip, mergeMap } = buildMergeInfo(rowCount, colCount);

  // 渲染原始表格
  let html = '<table><thead>';
  for (let r = 0; r < headerRows; r++) {
    html += '<tr>';
    for (let c = 0; c < colCount; c++) {
      if (skip[r][c]) continue;
      const key = `${r},${c}`;
      let attrs = '';
      if (mergeMap[key]) {
        if (mergeMap[key].rowspan > 1) attrs += ` rowspan="${mergeMap[key].rowspan}"`;
        if (mergeMap[key].colspan > 1) attrs += ` colspan="${mergeMap[key].colspan}"`;
      }
      const val = raw[r][c] !== undefined ? raw[r][c] : '';
      const content = cellContentHtml(val, r, c, 'table-img');
      html += `<th${attrs} title="${val}">${content}</th>`;
    }
    html += '</tr>';
  }
  html += '</thead><tbody>';
  for (let r = headerRows; r < rowCount; r++) {
    html += '<tr>';
    for (let c = 0; c < colCount; c++) {
      if (skip[r][c]) continue;
      const key = `${r},${c}`;
      let attrs = '';
      if (mergeMap[key]) {
        if (mergeMap[key].rowspan > 1) attrs += ` rowspan="${mergeMap[key].rowspan}"`;
        if (mergeMap[key].colspan > 1) attrs += ` colspan="${mergeMap[key].colspan}"`;
      }
      const val = raw[r][c] !== undefined ? raw[r][c] : '';
      const content = cellContentHtml(val, r, c, 'table-img');
      html += `<td${attrs} title="${val}">${content}</td>`;
    }
    html += '</tr>';
  }
  html += '</tbody></table>';
  document.getElementById('tableWrap').innerHTML = html;

  // 工资条/成绩单 slip 区
  const title = document.getElementById('customTitle').value;
  const company = document.getElementById('customCompany').value;
  const date = document.getElementById('customDate').value;

  // 准备 slip 表头行
  let jsonHeaderRows = raw.slice(0, headerRows);

  let slips = '';
  for (let r = headerRows; r < rowCount; r++) {
    slips += `<div class="single-slip">`;
    slips += `<div class="slip-title">${title}</div>`;
    slips += `<div class="slip-meta"><span>${company}</span><span>${date}</span></div>`;
    slips += '<table class="slip-table">';
    // 渲染表头（支持合并单元格，多行表头统一放在一个 thead 中）
    slips += '<thead>';
    for (let h = 0; h < jsonHeaderRows.length; h++) {
      slips += '<tr>';
      for (let c = 0; c < colCount; c++) {
        if (skip[h][c]) continue;
        const key = `${h},${c}`;
        let attrs = '';
        if (mergeMap[key]) {
          if (mergeMap[key].rowspan > 1) attrs += ` rowspan="${mergeMap[key].rowspan}"`;
          if (mergeMap[key].colspan > 1) attrs += ` colspan="${mergeMap[key].colspan}"`;
        }
        const val = jsonHeaderRows[h][c] !== undefined ? jsonHeaderRows[h][c] : '';
        const content = cellContentHtml(val, h, c, 'cell-img');
        slips += `<th${attrs}>${content}</th>`;
      }
      slips += '</tr>';
    }
    slips += '</thead>';
    // 渲染数据行
    slips += '<tbody><tr>';
    for (let c = 0; c < colCount; c++) {
      if (skip[r][c]) continue;
      const key = `${r},${c}`;
      let attrs = '';
      if (mergeMap[key]) {
        if (mergeMap[key].rowspan > 1) attrs += ` rowspan="${mergeMap[key].rowspan}"`;
        if (mergeMap[key].colspan > 1) attrs += ` colspan="${mergeMap[key].colspan}"`;
      }
      const val = raw[r][c] !== undefined ? raw[r][c] : '';
      const content = cellContentHtml(val, r, c, 'cell-img');
      slips += `<td${attrs} title="${val}">${content}</td>`;
    }
    slips += '</tr></tbody>';
    slips += '</table>';
    slips += '<hr class="cut-line" />';
    slips += '</div>';
  }
  document.getElementById('slipWrap').innerHTML = slips;
  // 预览后自动滚动到slip区
  if (slips) {
    setTimeout(() => {
      document.getElementById('slipWrap').scrollIntoView({ behavior: 'smooth' });
    }, 100);
  }
}

// 导出为PDF（A4自适应，导出slipWrap内容）
function exportPDF() {
  const slipWrap = document.getElementById('slipWrap');
  if (!slipWrap) return;
  // 显示导出中提示
  let tip = document.createElement('div');
  tip.id = 'exportingTip';
  tip.innerText = '正在导出中，请稍等...';
  tip.style.position = 'fixed';
  tip.style.left = '50%';
  tip.style.top = '30%';
  tip.style.transform = 'translate(-50%, -50%)';
  tip.style.background = 'rgba(34,34,34,0.95)';
  tip.style.color = '#fff';
  tip.style.fontSize = '20px';
  tip.style.padding = '22px 38px';
  tip.style.borderRadius = '10px';
  tip.style.zIndex = '9999';
  tip.style.boxShadow = '0 2px 16px #0005';
  document.body.appendChild(tip);
  // 获取所有单条模板
  const slips = Array.from(slipWrap.querySelectorAll('.single-slip'));
  if (slips.length === 0) { document.body.removeChild(tip); return; }
  const pdf = new window.jspdf.jsPDF({ unit: 'mm', format: 'a4' });
  const pageWidth = pdf.internal.pageSize.getWidth();
  const pageHeight = pdf.internal.pageSize.getHeight();
  let pagePending = false;
  let y = 0;
  // 递归渲染每条 slip，保证每条 slip 不被截断
  function renderSlipToCanvas(slip, cb) {
    html2canvas(slip, { scale: 2, useCORS: true, backgroundColor: '#fff' }).then(canvas => {
      cb(canvas);
    });
  }
  function addSlipToPDF(idx) {
    if (idx >= slips.length) {
      // 文件名：大标题+年月日时分秒
      const title = (document.getElementById('customTitle')?.value || '导出')
        .replace(/[/\\:*?"<>|]/g, '') // 去除非法字符
        .trim(); 
      const now = new Date();
      const pad = n => n < 10 ? '0' + n : n;
      const timeStr = `${now.getFullYear()}${pad(now.getMonth()+1)}${pad(now.getDate())}${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
      pdf.save(`${title}_${timeStr}.pdf`);
      // 移除导出中提示
      document.body.removeChild(tip);
      return;
    }
    renderSlipToCanvas(slips[idx], canvas => {
      const imgWidth = pageWidth;
      const imgHeight = canvas.height * imgWidth / canvas.width;
      // 如果当前页剩余空间不足，自动分页
      if (y + imgHeight > pageHeight - 2) {
        pdf.addPage();
        y = 0;
      }
      pdf.addImage(canvas.toDataURL('image/jpeg', 1.0), 'JPEG', 0, y, imgWidth, imgHeight);
      y += imgHeight;
      addSlipToPDF(idx + 1);
    });
  }
  // 首页不addPage
  y = 0;
  addSlipToPDF(0);
}

// 搜索
function searchTable() {
  const val = document.getElementById('searchInput').value.trim();
  if (!val) {
    filteredData = tableData;
    filteredIndices = tableDataIndices.slice();
    renderTable();
    document.getElementById('slipWrap').style.display = '';
    return;
  }
  // 支持多个关键词（逗号分隔），所有关键词都需匹配
  const keywords = val.split(',').map(s => s.trim()).filter(Boolean);
  const kept = [];
  for (let i = 0; i < tableData.length; i++) {
    const row = tableData[i];
    // 每个关键词都要在前5列任意单元格中出现
    const matched = keywords.every(kw => {
      for (let j = 0; j < Math.min(5, row.length); j++) {
        if ((row[j] + '').includes(kw)) return true;
      }
      return false;
    });
    if (matched) kept.push({ row, index: tableDataIndices[i] });
  }
  filteredData = kept.map(x => x.row);
  filteredIndices = kept.map(x => x.index);
  renderTable();
  // 只显示slipWrap中与搜索结果对应的条目
  // slipWrap每条对应filteredData的索引（row在tableData中的索引+headerRows-1）
  const slipWrap = document.getElementById('slipWrap');
  if (!slipWrap) return;
  if (!filteredData.length) {
    slipWrap.innerHTML = '<div style="color:#f56c6c;text-align:center;margin:30px 0 0 0;font-size:17px;">未找到匹配结果</div>';
    return;
  }
  // 重新渲染slipWrap，只显示匹配的
  const title = document.getElementById('customTitle').value;
  const company = document.getElementById('customCompany').value;
  const date = document.getElementById('customDate').value;
  const headerRows = Math.max(1, parseInt(document.getElementById('customHeaderRows').value) || 1);
  let slips = '';
  let jsonHeaderRows = [];
  if (window.lastJsonRaw && Array.isArray(window.lastJsonRaw)) {
    jsonHeaderRows = window.lastJsonRaw.slice(0, headerRows);
  } else {
    jsonHeaderRows = [tableHeader];
  }
  let colCount = tableHeader.length;
  // 补齐表头行
  jsonHeaderRows = jsonHeaderRows.map(row => {
    if (!Array.isArray(row)) row = [];
    if (row.length < colCount) return row.concat(Array(colCount - row.length).fill(''));
    return row;
  });
  // 计算表头合并信息
  const rawRowCount = window.lastJsonRaw ? window.lastJsonRaw.length : 1;
  const { skip, mergeMap } = buildMergeInfo(Math.min(rawRowCount, headerRows), colCount);
  for (let idx = 0; idx < filteredData.length; idx++) {
    const row = filteredData[idx];
    slips += `<div class="single-slip">`;
    slips += `<div class="slip-title">${title}</div>`;
    slips += `<div class="slip-meta"><span>${company}</span><span>${date}</span></div>`;
    slips += '<table class="slip-table">';
    slips += '<thead>';
    for (let h = 0; h < jsonHeaderRows.length; h++) {
      slips += '<tr>';
      for (let c = 0; c < colCount; c++) {
        if (skip[h] && skip[h][c]) continue;
        const key = `${h},${c}`;
        let attrs = '';
        if (mergeMap[key]) {
          if (mergeMap[key].rowspan > 1) attrs += ` rowspan="${mergeMap[key].rowspan}"`;
          if (mergeMap[key].colspan > 1) attrs += ` colspan="${mergeMap[key].colspan}"`;
        }
        const val = jsonHeaderRows[h][c] !== undefined ? jsonHeaderRows[h][c] : '';
        const content = cellContentHtml(val, h, c, 'cell-img');
        slips += `<th${attrs}>${content}</th>`;
      }
      slips += '</tr>';
    }
    slips += '</thead>';
    slips += '<tbody><tr>';
    for (let c = 0; c < colCount; c++) {
      const val = row[c] !== undefined ? row[c] : '';
      const content = cellContentHtml(val, filteredIndices[idx], c, 'cell-img');
      slips += `<td title="${val}">${content}</td>`;
    }
    slips += '</tr></tbody></table>';
    slips += '<hr class="cut-line" />';
    slips += '</div>';
  }
  slipWrap.innerHTML = slips;
}
