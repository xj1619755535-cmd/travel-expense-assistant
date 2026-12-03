(() => {
  'use strict';
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const XML_NS = 'http://www.w3.org/XML/1998/namespace';
  const DRAW_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const DRAW_A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PACKAGE_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const LABELS = {
    fuel: '加油 / 充电', toll: '过路费', meal: '餐饮费', hotel: '住宿费',
    material: '材料费', vehicle: '车辆杂费', allowance: '餐补 / 补贴'
  };
  const COLUMN = { fuel: 'C', toll: 'D', meal: 'E', hotel: 'F', material: 'G', vehicle: 'H' };
  const CATEGORIES = ['fuel', 'toll', 'meal', 'hotel', 'material', 'vehicle', 'allowance'];
  const money = value => Math.round((Number(value || 0) + Number.EPSILON) * 100) / 100;
  const directChild = (parent, tag) => Array.from(parent.children)
    .find(child => child.namespaceURI === NS && child.localName === tag);
  const getRows = data => Array.from(data.children)
    .filter(child => child.namespaceURI === NS && child.localName === 'row');
  const getCells = row => Array.from(row.children)
    .filter(child => child.namespaceURI === NS && child.localName === 'c');
  const getCell = (row, ref) => {
    const cell = getCells(row).find(item => item.getAttribute('r') === ref);
    if (!cell) throw new Error('报销模板缺少单元格 ' + ref);
    return cell;
  };
  const dateSerial = value => {
    const parts = value.split('-').map(Number);
    return Math.round((Date.UTC(parts[0], parts[1] - 1, parts[2]) - Date.UTC(1899, 11, 30)) / 86400000);
  };
  const dateLabel = value => {
    const parts = value.split('-').map(Number);
    return parts[0] + '年' + parts[1] + '月' + parts[2] + '日';
  };
  const today = () => {
    const d = new Date();
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' +
      String(d.getDate()).padStart(2, '0');
  };
  const moneyText = value => '¥' + money(value).toFixed(2);

  function clearCell(cell) {
    while (cell.firstChild) cell.removeChild(cell.firstChild);
    cell.removeAttribute('t');
  }
  function setText(cell, value) {
    clearCell(cell);
    cell.setAttribute('t', 'inlineStr');
    const inline = cell.ownerDocument.createElementNS(NS, 'is');
    const text = cell.ownerDocument.createElementNS(NS, 't');
    text.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    text.textContent = String(value == null ? '' : value);
    inline.appendChild(text);
    cell.appendChild(inline);
  }
  function setNumber(cell, value) {
    clearCell(cell);
    const node = cell.ownerDocument.createElementNS(NS, 'v');
    node.textContent = String(money(value));
    cell.appendChild(node);
  }
  function shiftRef(ref, offset) {
    return ref.replace(/(\$?[A-Z]{1,3}\$?)(\d+)/g, (whole, col, row) => {
      const n = Number(row);
      return col + (n >= 6 ? n + offset : n);
    });
  }
  function groupByDate(records) {
    const groups = new Map();
    for (const record of records) {
      if (!record.date || !LABELS[record.category]) continue;
      if (!groups.has(record.date)) groups.set(record.date, { date: record.date, totals: {}, records: [] });
      const group = groups.get(record.date);
      group.totals[record.category] = money((group.totals[record.category] || 0) + Number(record.amount || 0));
      group.records.push(record);
    }
    return Array.from(groups.values()).sort((a, b) => a.date.localeCompare(b.date));
  }
  function remarks(group) {
    return group.records.map(record => {
      const label = LABELS[record.category];
      const note = String(record.note || '').trim();
      const photos = record.photoIds && record.photoIds.length ? '发票照片 ' + record.photoIds.length + ' 张' : '';
      const details = [note, photos].filter(Boolean).join('，');
      const amount = record.category === 'allowance' ? ' ' + moneyText(record.amount) : '';
      return label + amount + (details ? '：' + details : '');
    }).join('；').slice(0, 32000);
  }

  function updateRows(sheet, groups) {
    const data = directChild(sheet, 'sheetData');
    if (!data) throw new Error('报销模板中未找到工作表数据区域');
    const originalRows = getRows(data);
    const sample = originalRows.find(row => row.getAttribute('r') === '5');
    if (!sample || !originalRows.some(row => row.getAttribute('r') === '6')) {
      throw new Error('报销模板缺少明细行或合计行');
    }
    const outputGroups = groups.length ? groups : [{ date: '', totals: {}, records: [] }];
    const extra = outputGroups.length - 1;
    if (extra > 0) {
      for (const row of originalRows) {
        const old = Number(row.getAttribute('r'));
        if (old < 6) continue;
        row.setAttribute('r', String(old + extra));
        for (const cell of getCells(row)) cell.setAttribute('r', shiftRef(cell.getAttribute('r'), extra));
      }
      const dimension = directChild(sheet, 'dimension');
      if (dimension) dimension.setAttribute('ref', 'A1:J' + (15 + extra));
      const merges = directChild(sheet, 'mergeCells');
      if (merges) {
        for (const merge of Array.from(merges.children)) {
          merge.setAttribute('ref', shiftRef(merge.getAttribute('ref'), extra));
        }
      }
    }
    const totalRow = getRows(data).find(row => Number(row.getAttribute('r')) === 6 + extra);
    const additionalRows = [];
    for (let i = 1; i < outputGroups.length; i += 1) {
      const clone = sample.cloneNode(true);
      const rowNum = 5 + i;
      clone.setAttribute('r', String(rowNum));
      for (const cell of getCells(clone)) {
        const col = cell.getAttribute('r').match(/^[A-Z]+/)[0];
        cell.setAttribute('r', col + rowNum);
      }
      data.insertBefore(clone, totalRow);
      additionalRows.push(clone);
    }
    const detailRows = [sample].concat(additionalRows);
    const expenseColumns = ['C', 'D', 'E', 'F', 'G', 'H'];
    detailRows.forEach((row, index) => {
      const group = outputGroups[index];
      const number = row.getAttribute('r');
      setText(getCell(row, 'A' + number), String(index + 1));
      if (group.date) setNumber(getCell(row, 'B' + number), dateSerial(group.date));
      else setText(getCell(row, 'B' + number), '');
      for (const col of expenseColumns) {
        const category = Object.keys(COLUMN).find(key => COLUMN[key] === col);
        setNumber(getCell(row, col + number), group.totals[category] || 0);
      }
      const total = CATEGORIES.reduce((sum, key) => sum + Number(group.totals[key] || 0), 0);
      setNumber(getCell(row, 'I' + number), total);
      setText(getCell(row, 'J' + number), remarks(group));
    });
    const sums = {};
    for (const category of CATEGORIES) {
      sums[category] = money(groups.reduce((sum, group) => sum + Number(group.totals[category] || 0), 0));
    }
    for (const col of expenseColumns) {
      const category = Object.keys(COLUMN).find(key => COLUMN[key] === col);
      setNumber(getCell(totalRow, col + totalRow.getAttribute('r')), sums[category]);
    }
    const grandTotal = CATEGORIES.reduce((sum, key) => sum + sums[key], 0);
    setNumber(getCell(totalRow, 'I' + totalRow.getAttribute('r')), grandTotal);
    const photoCount = groups.reduce((sum, group) => sum +
      group.records.reduce((n, record) => n +
        (record.photoBlobs ? record.photoBlobs.filter(Boolean).length : (record.photoIds ? record.photoIds.length : 0)), 0), 0);
    const totalRemark = [
      sums.allowance ? '餐补 / 补贴合计 ' + moneyText(sums.allowance) : '',
      photoCount ? '发票照片合计 ' + photoCount + ' 张（已放入下方粘贴区）' : ''
    ].filter(Boolean).join('；');
    setText(getCell(totalRow, 'J' + totalRow.getAttribute('r')), totalRemark);
  }

  function updateHeading(sheet, profile, groups) {
    const data = directChild(sheet, 'sheetData');
    const rows = getRows(data);
    const heading = rows.find(row => row.getAttribute('r') === '2');
    const project = rows.find(row => row.getAttribute('r') === '3');
    if (!heading || !project) throw new Error('报销模板缺少抬头信息行');
    setText(getCell(heading, 'A2'), '部门：' + (profile.department || ''));
    setText(getCell(heading, 'C2'), '报销人：' + (profile.reporter || ''));
    const dates = groups.map(group => group.date).filter(Boolean).sort();
    const start = profile.startDate || dates[0] || '';
    const end = profile.endDate || dates[dates.length - 1] || start;
    setText(getCell(heading, 'F2'), start ? dateLabel(start) + '至' + dateLabel(end) : '');
    setText(getCell(project, 'A3'),
      '项目名称：' + String(profile.project || '').trim() +
      '                                                        报销日期：' + today());
  }

  async function addInvoicePhotos(zip, sheet, records, extraRows) {
    const zones = new Map([[11, []], [13, []], [15, []]]);
    for (const record of records || []) {
      const baseRow = record.category === 'fuel' || record.category === 'toll' ? 11 :
        record.category === 'hotel' ? 13 : 15;
      const zone = zones.get(baseRow);
      for (const blob of record.photoBlobs || []) {
        if (!blob || typeof blob.arrayBuffer !== 'function') continue;
        const bitmap = await createImageBitmap(blob);
        const image = {
          width: bitmap.width,
          height: bitmap.height,
          data: new Uint8Array(await blob.arrayBuffer())
        };
        if (typeof bitmap.close === 'function') bitmap.close();
        zone.push(image);
      }
    }

    const columnStarts = [0, 3, 6, 8];
    const imageRows = [];
    let imageIndex = 0;
    for (const [baseRow, images] of zones) {
      if (!images.length) continue;
      const currentRow = baseRow + extraRows;
      const rowNode = getRows(directChild(sheet, 'sheetData'))
        .find(row => Number(row.getAttribute('r')) === currentRow);
      if (!rowNode) throw new Error('报销模板缺少发票粘贴区第 ' + currentRow + ' 行');
      const gridRows = Math.ceil(images.length / columnStarts.length);
      rowNode.setAttribute('ht', String(Math.max(200, gridRows * 200)));
      rowNode.setAttribute('customHeight', '1');

      images.forEach((image, index) => {
        const gridRow = Math.floor(index / columnStarts.length);
        const scale = Math.min(300 / image.width, 215 / image.height, 1);
        const widthPx = Math.max(1, Math.round(image.width * scale));
        const heightPx = Math.max(1, Math.round(image.height * scale));
        imageRows.push({
          image,
          row: currentRow - 1,
          rowOffset: gridRow * 2540000 + 238125,
          column: columnStarts[index % columnStarts.length],
          columnOffset: 28575,
          width: widthPx * 9525,
          height: heightPx * 9525,
          imageId: ++imageIndex
        });
      });
    }
    if (!imageRows.length) return 0;

    const drawingParts = imageRows.map(item => {
      zip.file('xl/media/invoice-' + item.imageId + '.jpg', item.image.data, { compression: 'STORE' });
      return `<xdr:oneCellAnchor><xdr:from><xdr:col>${item.column}</xdr:col><xdr:colOff>${item.columnOffset}</xdr:colOff><xdr:row>${item.row}</xdr:row><xdr:rowOff>${item.rowOffset}</xdr:rowOff></xdr:from><xdr:ext cx="${item.width}" cy="${item.height}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${item.imageId}" name="发票照片 ${item.imageId}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId${item.imageId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${item.width}" cy="${item.height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`;
    }).join('');
    zip.file('xl/drawings/drawing1.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="${DRAW_NS}" xmlns:a="${DRAW_A_NS}" xmlns:r="${OFFICE_REL_NS}">${drawingParts}</xdr:wsDr>`);
    const drawingRels = imageRows.map(item =>
      `<Relationship Id="rId${item.imageId}" Type="${OFFICE_REL_NS}/image" Target="../media/invoice-${item.imageId}.jpg"/>`
    ).join('');
    zip.file('xl/drawings/_rels/drawing1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PACKAGE_REL_NS}">${drawingRels}</Relationships>`);

    const parser = new DOMParser();
    const typesFile = zip.file('[Content_Types].xml');
    if (!typesFile) throw new Error('报销模板缺少文件类型定义');
    const typesDoc = parser.parseFromString(await typesFile.async('string'), 'application/xml');
    const typesRoot = typesDoc.documentElement;
    if (typesDoc.querySelector('parsererror')) throw new Error('报销模板类型定义无法读取');
    if (!Array.from(typesRoot.children).some(node => node.localName === 'Default' && node.getAttribute('Extension') === 'jpg')) {
      const jpeg = typesDoc.createElementNS(CONTENT_TYPES_NS, 'Default');
      jpeg.setAttribute('Extension', 'jpg');
      jpeg.setAttribute('ContentType', 'image/jpeg');
      const firstOverride = Array.from(typesRoot.children).find(node => node.localName === 'Override');
      if (firstOverride) typesRoot.insertBefore(jpeg, firstOverride);
      else typesRoot.appendChild(jpeg);
    }
    const drawingOverride = typesDoc.createElementNS(CONTENT_TYPES_NS, 'Override');
    drawingOverride.setAttribute('PartName', '/xl/drawings/drawing1.xml');
    drawingOverride.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.drawing+xml');
    typesRoot.appendChild(drawingOverride);
    zip.file('[Content_Types].xml', new XMLSerializer().serializeToString(typesDoc));

    const relsFile = zip.file('xl/worksheets/_rels/sheet1.xml.rels');
    if (relsFile) throw new Error('报销模板的工作表已有其他对象，无法安全加入发票照片');
    zip.file('xl/worksheets/_rels/sheet1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PACKAGE_REL_NS}"><Relationship Id="rIdTravelExpenseDrawing" Type="${OFFICE_REL_NS}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`);
    sheet.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:r', OFFICE_REL_NS);
    const drawing = sheet.ownerDocument.createElementNS(NS, 'drawing');
    drawing.setAttributeNS(OFFICE_REL_NS, 'r:id', 'rIdTravelExpenseDrawing');
    const afterDrawing = new Set(['legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst']);
    const insertionPoint = Array.from(sheet.children).find(node => afterDrawing.has(node.localName));
    if (insertionPoint) sheet.insertBefore(drawing, insertionPoint);
    else sheet.appendChild(drawing);
    return imageRows.length;
  }

  async function exportWorkbook(data) {
    const response = await fetch('assets/travel-expense-template.xlsx');
    if (!response.ok) throw new Error('无法读取报销模板，请刷新页面后再试');
    const zip = await JSZip.loadAsync(await response.arrayBuffer());
    const file = zip.file('xl/worksheets/sheet1.xml');
    if (!file) throw new Error('报销模板文件缺少工作表');
    const parser = new DOMParser();
    const workbookDoc = parser.parseFromString(await file.async('string'), 'application/xml');
    if (workbookDoc.querySelector('parsererror')) throw new Error('报销模板格式无法读取');
    const sheet = workbookDoc.documentElement;
    const groups = groupByDate(data.records || []);
    updateHeading(sheet, data.profile || {}, groups);
    updateRows(sheet, groups);
    await addInvoicePhotos(zip, sheet, data.records || [], Math.max(0, groups.length - 1));
    zip.file('xl/worksheets/sheet1.xml', new XMLSerializer().serializeToString(workbookDoc));
    const blob = await zip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });
    if (window.TravelExpenseAndroid && typeof window.TravelExpenseAndroid.saveWorkbook === 'function') {
      const encoded = await new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onerror = () => reject(new Error('无法读取导出的报销表'));
        reader.onload = () => {
          const result = String(reader.result || '');
          const comma = result.indexOf(',');
          if (comma < 0) reject(new Error('无法转换导出的报销表'));
          else resolve(result.slice(comma + 1));
        };
        reader.readAsDataURL(blob);
      });
      window.TravelExpenseAndroid.saveWorkbook('差旅费用报销表.xlsx', encoded);
      return;
    }
    const url = URL.createObjectURL(blob);
    const link = window.document.createElement('a');
    link.href = url;
    link.download = '差旅费用报销表.xlsx';
    window.document.body.appendChild(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 3000);
  }
  window.exportTravelWorkbook = exportWorkbook;
})();

