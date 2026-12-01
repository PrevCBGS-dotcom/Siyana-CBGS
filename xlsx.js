'use strict';
// Excel workbook exporter: one worksheet per task status, with photos embedded in cells.
const fs = require('node:fs');
const path = require('node:path');
const zlib = require('node:zlib');

const TZ = 'Africa/Casablanca';
const TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

const crc32 = buffer => {
  let crc = 0xFFFFFFFF;
  for (const byte of buffer) crc = TABLE[(crc ^ byte) & 0xFF] ^ (crc >>> 8);
  return (crc ^ 0xFFFFFFFF) >>> 0;
};

function zip(files) {
  const local = [], central = [];
  let offset = 0;
  for (const file of files) {
    const name = Buffer.from(file.name, 'utf8');
    const raw = Buffer.isBuffer(file.data) ? file.data : Buffer.from(file.data, 'utf8');
    const compressed = zlib.deflateRawSync(raw);
    const crc = crc32(raw);
    const localHeader = Buffer.alloc(30);
    localHeader.writeUInt32LE(0x04034b50, 0);
    localHeader.writeUInt16LE(20, 4);
    localHeader.writeUInt16LE(0x0800, 6);
    localHeader.writeUInt16LE(8, 8);
    localHeader.writeUInt16LE(0x21, 12);
    localHeader.writeUInt32LE(crc, 14);
    localHeader.writeUInt32LE(compressed.length, 18);
    localHeader.writeUInt32LE(raw.length, 22);
    localHeader.writeUInt16LE(name.length, 26);
    local.push(localHeader, name, compressed);

    const centralHeader = Buffer.alloc(46);
    centralHeader.writeUInt32LE(0x02014b50, 0);
    centralHeader.writeUInt16LE(20, 4);
    centralHeader.writeUInt16LE(20, 6);
    centralHeader.writeUInt16LE(0x0800, 8);
    centralHeader.writeUInt16LE(8, 10);
    centralHeader.writeUInt16LE(0x21, 14);
    centralHeader.writeUInt32LE(crc, 16);
    centralHeader.writeUInt32LE(compressed.length, 20);
    centralHeader.writeUInt32LE(raw.length, 24);
    centralHeader.writeUInt16LE(name.length, 28);
    centralHeader.writeUInt32LE(offset, 42);
    central.push(centralHeader, name);
    offset += localHeader.length + name.length + compressed.length;
  }

  const centralBuffer = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(files.length, 8);
  end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(centralBuffer.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...local, centralBuffer, end]);
}

const xml = value => String(value ?? '')
  .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
  .replace(/[&<>\"]/g, character => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '\"': '&quot;' }[character]));
const columnName = index => {
  let name = '';
  for (index++; index > 0; index = Math.floor((index - 1) / 26)) name = String.fromCharCode(65 + ((index - 1) % 26)) + name;
  return name;
};
const day = milliseconds => new Intl.DateTimeFormat('sv-SE', { timeZone: TZ }).format(new Date(milliseconds));
const dateTime = value => {
  if (!value) return '';
  const date = typeof value === 'number' ? new Date(value) : new Date(value);
  if (Number.isNaN(date.getTime())) return String(value);
  return new Intl.DateTimeFormat('sv-SE', {
    timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit',
  }).format(date);
};
const cap = value => {
  const text = String(value ?? '');
  return text ? text.charAt(0).toUpperCase() + text.slice(1) : '';
};
const elapsedMinutes = (start, end) => start && end ? Math.max(0, Math.round((Number(end) - Number(start)) / 60000)) : 0;
const elapsedText = minutes => `${Math.floor(minutes / 60)} h ${String(minutes % 60).padStart(2, '0')} min`;
const lateDays = (dueDate, end = Date.now()) => {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(dueDate || ''))) return 0;
  const due = Date.parse(`${dueDate}T00:00:00Z`);
  const actual = Date.parse(`${day(end)}T00:00:00Z`);
  return Number.isFinite(due) && Number.isFinite(actual) ? Math.max(0, Math.floor((actual - due) / 86400000)) : 0;
};

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function worksheet(header, rows, widths, images) {
  const allRows = [header, ...rows];
  const cols = widths.map((width, index) => `<col min="${index + 1}" max="${index + 1}" width="${width}" customWidth="1"/>`).join('');
  const sheetRows = allRows.map((row, rowIndex) => {
    const cells = row.map((value, columnIndex) => {
      const ref = `${columnName(columnIndex)}${rowIndex + 1}`;
      if (typeof value === 'number' && Number.isFinite(value)) return `<c r="${ref}"><v>${value}</v></c>`;
      return `<c r="${ref}" t="inlineStr"${rowIndex === 0 ? ' s="1"' : ''}><is><t xml:space="preserve">${xml(value)}</t></is></c>`;
    }).join('');
    const height = rowIndex > 0 && images.some(image => image.row === rowIndex) ? ' ht="62" customHeight="1"' : '';
    return `<row r="${rowIndex + 1}"${height}>${cells}</row>`;
  }).join('');
  const drawing = images.length ? '<drawing r:id="rIdDrawing"/>' : '';
  const sheetXml = `${HEAD}<worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="18"/><cols>${cols}</cols><sheetData>${sheetRows}</sheetData><autoFilter ref="A1:${columnName(header.length - 1)}${Math.max(1, allRows.length)}"/>${drawing}</worksheet>`;
  if (!images.length) return { sheetXml };

  const anchors = images.map((image, index) => {
    const col = image.kind === 'start' ? header.length - 2 : header.length - 1;
    const row = image.row;
    return `<xdr:oneCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1047750" cy="590550"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${index + 1}" name="Photo ${index + 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId${index + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`;
  }).join('');
  const drawingXml = `${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL_NS}">${anchors}</xdr:wsDr>`;
  const drawingRels = `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${images.map((image, index) => `<Relationship Id="rId${index + 1}" Type="${REL_NS}/image" Target="../media/image${image.mediaId}.jpg"/>`).join('')}</Relationships>`;
  const worksheetRels = `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="${REL_NS}/drawing" Target="../drawings/drawing${images.sheetId}.xml"/></Relationships>`;
  return { sheetXml, drawingXml, drawingRels, worksheetRels };
}

function getPhoto(id, kind) {
  if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(String(id || ''))) return null;
  const dataDir = path.resolve(process.env.DATA_DIR || path.join(__dirname, 'data'));
  try {
    const photo = fs.readFileSync(path.join(dataDir, 'photos', `${id}-${kind}.jpg`));
    return photo.length >= 4 && photo[0] === 0xff && photo[1] === 0xd8 && photo[2] === 0xff ? photo : null;
  } catch { return null; }
}

function buildWorkbook({ tasks = [], history = [] }) {
  const headers = [
    'Utilisateur', 'Tâche', 'Description', 'Ligne', 'Type', 'Équipement', 'Outils nécessaires', 'Emplacement',
    'Date planifiée', 'Statut', 'Date de création', 'Début intervention', 'Retard (jours)',
    'Commentaire prise en charge', 'Durée', 'Photo Avant intervention', 'Photo Après intervention',
  ];
  const widths = [16, 34, 42, 12, 16, 26, 34, 28, 16, 18, 22, 22, 15, 36, 20, 22, 22];
  const sortByOwnerAndDueDate = list => [...list].sort((a, b) => String(a.owner || '').localeCompare(String(b.owner || '')) || String(a.dueDate || '').localeCompare(String(b.dueDate || '')));
  const media = [];
  const sheets = [
    { name: 'Action planifiée', tasks: sortByOwnerAndDueDate(tasks.filter(task => task.status !== 'taken')), kind: 'planned' },
    { name: 'Action en cours', tasks: sortByOwnerAndDueDate(tasks.filter(task => task.status === 'taken')), kind: 'active' },
    { name: 'Action clôturée', tasks: sortByOwnerAndDueDate(history), kind: 'closed' },
  ];
  const parts = [];

  for (let sheetIndex = 0; sheetIndex < sheets.length; sheetIndex++) {
    const current = sheets[sheetIndex];
    const images = [];
    const rows = current.tasks.map((task, index) => {
      const closed = current.kind === 'closed';
      const started = Number(task.startedAt) || 0;
      const ended = Number(task.endedAt) || 0;
      const duration = closed ? elapsedMinutes(started, ended) : current.kind === 'active' ? elapsedMinutes(started, Date.now()) : 0;
      const recordId = task.id;
      const excelRow = index + 1;
      for (const [kind, fieldIndex] of [['start', headers.length - 2], ['end', headers.length - 1]]) {
        const photo = getPhoto(recordId, kind);
        if (photo) {
          const mediaId = media.length + 1;
          media.push({ mediaId, data: photo });
          images.push({ kind, row: excelRow, mediaId });
        }
      }
      return [
        cap(task.owner), task.title || '', task.description || '', task.line || '', task.type || '', task.equipment || '',
        task.tools || '', task.location || '', task.dueDate || '', closed ? 'Clôturée' : current.kind === 'active' ? 'En cours' : 'Planifiée',
        dateTime(task.createdAt), dateTime(task.startedAt), lateDays(task.dueDate, closed ? (ended || Date.now()) : Date.now()),
        task.startComment || '', closed ? `${duration} min (${elapsedText(duration)})` : current.kind === 'active' ? `${duration} min (${elapsedText(duration)})` : '',
        getPhoto(recordId, 'start') ? 'Photo intégrée' : 'Non disponible', getPhoto(recordId, 'end') ? 'Photo intégrée' : 'Non disponible',
      ];
    });
    const worksheetImages = images.map(image => ({ ...image, sheetId: sheetIndex + 1 }));
    const generated = worksheet(headers, rows, widths, worksheetImages);
    parts.push({ index: sheetIndex + 1, ...generated });
  }

  const contentOverrides = [1, 2, 3].map(index => `<Override PartName="/xl/worksheets/sheet${index}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('');
  const drawingOverrides = parts.filter(part => part.drawingXml).map(part => `<Override PartName="/xl/drawings/drawing${part.index}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`).join('');
  const workbookRelationships = parts.map(part => `<Relationship Id="rId${part.index}" Type="${REL_NS}/worksheet" Target="worksheets/sheet${part.index}.xml"/>`).join('');
  const sheetEntries = parts.map(part => `<sheet name="${xml(sheets[part.index - 1].name)}" sheetId="${part.index}" r:id="rId${part.index}"/>`).join('');
  const files = [
    { name: '[Content_Types].xml', data: `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpg" ContentType="image/jpeg"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${contentOverrides}${drawingOverrides}</Types>` },
    { name: '_rels/.rels', data: `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
    { name: 'xl/workbook.xml', data: `${HEAD}<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets>${sheetEntries}</sheets></workbook>` },
    { name: 'xl/_rels/workbook.xml.rels', data: `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${workbookRelationships}<Relationship Id="rId4" Type="${REL_NS}/styles" Target="styles.xml"/></Relationships>` },
    { name: 'xl/styles.xml', data: `${HEAD}<styleSheet xmlns="${MAIN_NS}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>` },
  ];
  for (const part of parts) {
    files.push({ name: `xl/worksheets/sheet${part.index}.xml`, data: part.sheetXml });
    if (part.worksheetRels) files.push({ name: `xl/worksheets/_rels/sheet${part.index}.xml.rels`, data: part.worksheetRels });
    if (part.drawingXml) {
      files.push({ name: `xl/drawings/drawing${part.index}.xml`, data: part.drawingXml });
      files.push({ name: `xl/drawings/_rels/drawing${part.index}.xml.rels`, data: part.drawingRels });
    }
  }
  for (const image of media) files.push({ name: `xl/media/image${image.mediaId}.jpg`, data: image.data });
  return zip(files);
}

module.exports = { buildWorkbook, day };
