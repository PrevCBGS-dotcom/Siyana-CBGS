'use strict';

// Builds an Excel workbook with three task-status sheets and embeds task photos.
const fs = require('node:fs');
const path = require('node:path');
const zlib = require('node:zlib');

const TZ = 'Africa/Casablanca';

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
    }
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(buffer) {
  let crc = 0xFFFFFFFF;
  for (const byte of buffer) {
    crc = CRC_TABLE[(crc ^ byte) & 0xFF] ^ (crc >>> 8);
  }
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

// Create the ZIP container used by .xlsx files.
function zip(files) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const file of files) {
    const name = Buffer.from(file.name, 'utf8');
    const raw = Buffer.isBuffer(file.data)
      ? file.data
      : Buffer.from(file.data, 'utf8');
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

    localParts.push(localHeader, name, compressed);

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

    centralParts.push(centralHeader, name);
    offset += localHeader.length + name.length + compressed.length;
  }

  const centralDirectory = Buffer.concat(centralParts);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(files.length, 8);
  end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(centralDirectory.length, 12);
  end.writeUInt32LE(offset, 16);

  return Buffer.concat([...localParts, centralDirectory, end]);
}

const escapeXml = value =>
  String(value ?? '')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/[&<>"]/g, character => ({
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
    }[character]));

function columnName(index) {
  let name = '';
  for (index++; index > 0; index = Math.floor((index - 1) / 26)) {
    name = String.fromCharCode(65 + ((index - 1) % 26)) + name;
  }
  return name;
}

const day = milliseconds =>
  new Intl.DateTimeFormat('sv-SE', { timeZone: TZ }).format(new Date(milliseconds));

function dateTime(value) {
  if (!value) return '';

  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return String(value);

  return new Intl.DateTimeFormat('sv-SE', {
    timeZone: TZ,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
  }).format(date);
}

function elapsedMinutes(start, end) {
  if (!start || !end) return 0;
  return Math.max(0, Math.round((Number(end) - Number(start)) / 60000));
}

function elapsedText(minutes) {
  return `${Math.floor(minutes / 60)} h ${String(minutes % 60).padStart(2, '0')} min`;
}

function daysLate(dueDate, referenceTime) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(dueDate || ''))) return 0;

  const due = Date.parse(`${dueDate}T00:00:00Z`);
  const referenceDate = day(referenceTime);
  const reference = Date.parse(`${referenceDate}T00:00:00Z`);

  if (!Number.isFinite(due) || !Number.isFinite(reference)) return 0;
  return Math.max(0, Math.floor((reference - due) / 86400000));
}

function capitalize(value) {
  const text = String(value ?? '');
  return text ? text.charAt(0).toUpperCase() + text.slice(1) : '';
}

const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function makeWorksheet(header, rows, widths, images, sheetNumber) {
  const allRows = [header, ...rows];

  const columns = widths
    .map((width, index) =>
      `<col min="${index + 1}" max="${index + 1}" width="${width}" customWidth="1"/>`)
    .join('');

  const rowXml = allRows.map((row, rowIndex) => {
    const cells = row.map((value, columnIndex) => {
      const cellRef = `${columnName(columnIndex)}${rowIndex + 1}`;

      if (typeof value === 'number' && Number.isFinite(value)) {
        return `<c r="${cellRef}"><v>${value}</v></c>`;
      }

      const style = rowIndex === 0 ? ' s="1"' : '';
      return `<c r="${cellRef}" t="inlineStr"${style}><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`;
    }).join('');

    const hasPhoto = rowIndex > 0 &&
      images.some(image => image.row === rowIndex);
    const height = hasPhoto ? ' ht="62" customHeight="1"' : '';

    return `<row r="${rowIndex + 1}"${height}>${cells}</row>`;
  }).join('');

  const drawingTag = images.length ? '<drawing r:id="rIdDrawing"/>' : '';
  const sheetXml =
    `${XML_HEADER}<worksheet xmlns="${MAIN_NS}" xmlns:r="${OFFICE_REL_NS}">` +
    '<sheetViews><sheetView workbookViewId="0">' +
    '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
    '</sheetView></sheetViews>' +
    '<sheetFormatPr defaultRowHeight="18"/>' +
    `<cols>${columns}</cols>` +
    `<sheetData>${rowXml}</sheetData>` +
    `<autoFilter ref="A1:${columnName(header.length - 1)}${Math.max(1, allRows.length)}"/>` +
    `${drawingTag}</worksheet>`;

  if (!images.length) return { sheetXml };

  const anchors = images.map((image, index) => {
    return (
      '<xdr:oneCellAnchor>' +
        `<xdr:from><xdr:col>${image.column}</xdr:col><xdr:colOff>0</xdr:colOff>` +
        `<xdr:row>${image.row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
        '<xdr:ext cx="1047750" cy="590550"/>' +
        '<xdr:pic>' +
          `<xdr:nvPicPr><xdr:cNvPr id="${index + 1}" name="Photo ${index + 1}"/>` +
          '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
          `<xdr:blipFill><a:blip r:embed="rId${index + 1}"/>` +
          '<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
          '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>' +
        '</xdr:pic>' +
        '<xdr:clientData/>' +
      '</xdr:oneCellAnchor>'
    );
  }).join('');

  const drawingXml =
    `${XML_HEADER}<xdr:wsDr ` +
    'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    `xmlns:r="${OFFICE_REL_NS}">${anchors}</xdr:wsDr>`;

  const drawingRelationships =
    `${XML_HEADER}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    images.map((image, index) =>
      `<Relationship Id="rId${index + 1}" Type="${OFFICE_REL_NS}/image" Target="../media/image${image.mediaId}.jpg"/>`
    ).join('') +
    '</Relationships>';

  const worksheetRelationships =
    `${XML_HEADER}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rIdDrawing" Type="${OFFICE_REL_NS}/drawing" Target="../drawings/drawing${sheetNumber}.xml"/>` +
    '</Relationships>';

  return { sheetXml, drawingXml, drawingRelationships, worksheetRelationships };
}

function readPhoto(taskId, kind) {
  if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(String(taskId || ''))) {
    return null;
  }

  const dataDirectory = path.resolve(
    process.env.DATA_DIR || path.join(__dirname, 'data')
  );

  try {
    const photo = fs.readFileSync(
      path.join(dataDirectory, 'photos', `${taskId}-${kind}.jpg`)
    );

    if (photo.length < 4 || photo[0] !== 0xFF || photo[1] !== 0xD8 || photo[2] !== 0xFF) {
      return null;
    }

    return photo;
  } catch {
    return null;
  }
}

function buildWorkbook({ tasks = [], history = [] }) {
  const header = [
    'Utilisateur',
    'Tâche',
    'Description',
    'Ligne',
    'Type',
    'Équipement',
    'Outils nécessaires',
    'Emplacement',
    'Date planifiée',
    'Statut',
    'Date de création',
    'Date de prise en charge',
    'Date de clôture',
    'Retard (jours)',
    'Durée (minutes)',
    'Durée',
    'Commentaire prise en charge',
    'Avant intervention',
    'Après intervention',
  ];

  const widths = [
    16, 34, 42, 12, 16, 26, 34, 28, 16, 18,
    22, 22, 22, 15, 18, 20, 36, 24, 24,
  ];

  const sheets = [
    {
      name: 'Action planifiée',
      status: 'planned',
      tasks: [...tasks]
        .filter(task => task.status !== 'taken')
        .sort((a, b) =>
          String(a.owner || '').localeCompare(String(b.owner || '')) ||
          String(a.dueDate || '').localeCompare(String(b.dueDate || ''))
        ),
    },
    {
      name: 'Action en cours',
      status: 'active',
      tasks: [...tasks]
        .filter(task => task.status === 'taken')
        .sort((a, b) =>
          String(a.owner || '').localeCompare(String(b.owner || '')) ||
          String(a.dueDate || '').localeCompare(String(b.dueDate || ''))
        ),
    },
    {
      name: 'Action clôturée',
      status: 'closed',
      tasks: [...history]
        .sort((a, b) =>
          String(a.owner || '').localeCompare(String(b.owner || '')) ||
          String(a.dueDate || '').localeCompare(String(b.dueDate || ''))
        ),
    },
  ];

  const mediaFiles = [];
  const worksheetParts = [];

  for (let sheetIndex = 0; sheetIndex < sheets.length; sheetIndex++) {
    const currentSheet = sheets[sheetIndex];
    const images = [];

    const rows = currentSheet.tasks.map((task, taskIndex) => {
      const start = Number(task.startedAt) || 0;
      const end = Number(task.endedAt) || 0;
      const now = Date.now();

      const duration = currentSheet.status === 'closed'
        ? elapsedMinutes(start, end)
        : currentSheet.status === 'active'
          ? elapsedMinutes(start, now)
          : 0;

      const photoStart = readPhoto(task.id, 'start');
      const photoEnd = readPhoto(task.id, 'end');

      // Spreadsheet row 1 is the header, so task data begins at row 2.
      // Drawing anchors use zero-based row numbers.
      const drawingRow = taskIndex + 1;

      if (photoStart) {
        const mediaId = mediaFiles.length + 1;
        mediaFiles.push({ mediaId, data: photoStart });
        images.push({
          row: drawingRow,
          column: header.length - 2,
          mediaId,
        });
      }

      if (photoEnd) {
        const mediaId = mediaFiles.length + 1;
        mediaFiles.push({ mediaId, data: photoEnd });
        images.push({
          row: drawingRow,
          column: header.length - 1,
          mediaId,
        });
      }

      const referenceTime = currentSheet.status === 'closed' && end
        ? end
        : now;

      return [
        capitalize(task.owner),
        task.title || '',
        task.description || '',
        task.line || '',
        task.type || '',
        task.equipment || '',
        task.tools || '',
        task.location || '',
        task.dueDate || '',
        currentSheet.status === 'closed'
          ? 'Clôturée'
          : currentSheet.status === 'active'
            ? 'En cours'
            : 'Planifiée',
        dateTime(task.createdAt),
        dateTime(task.startedAt),
        dateTime(task.endedAt),
        daysLate(task.dueDate, referenceTime),
        duration,
        currentSheet.status === 'planned'
          ? ''
          : `${duration} min (${elapsedText(duration)})`,
        task.startComment || '',
        photoStart ? 'Photo intégrée' : 'Non disponible',
        photoEnd ? 'Photo intégrée' : 'Non disponible',
      ];
    });

    worksheetParts.push({
      index: sheetIndex + 1,
      ...makeWorksheet(header, rows, widths, images, sheetIndex + 1),
    });
  }

  const worksheetOverrides = worksheetParts
    .map(part =>
      `<Override PartName="/xl/worksheets/sheet${part.index}.xml" ` +
      'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    ).join('');

  const drawingOverrides = worksheetParts
    .filter(part => part.drawingXml)
    .map(part =>
      `<Override PartName="/xl/drawings/drawing${part.index}.xml" ` +
      'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
    ).join('');

  const workbookRelationships = worksheetParts
    .map(part =>
      `<Relationship Id="rId${part.index}" Type="${OFFICE_REL_NS}/worksheet" ` +
      `Target="worksheets/sheet${part.index}.xml"/>`
    ).join('');

  const workbookSheets = worksheetParts
    .map(part =>
      `<sheet name="${escapeXml(sheets[part.index - 1].name)}" ` +
      `sheetId="${part.index}" r:id="rId${part.index}"/>`
    ).join('');

  const files = [
    {
      name: '[Content_Types].xml',
      data:
        `${XML_HEADER}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Default Extension="jpg" ContentType="image/jpeg"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        `${worksheetOverrides}${drawingOverrides}</Types>`,
    },
    {
      name: '_rels/.rels',
      data:
        `${XML_HEADER}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/>` +
        '</Relationships>',
    },
    {
      name: 'xl/workbook.xml',
      data:
        `${XML_HEADER}<workbook xmlns="${MAIN_NS}" xmlns:r="${OFFICE_REL_NS}">` +
        `<sheets>${workbookSheets}</sheets></workbook>`,
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      data:
        `${XML_HEADER}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `${workbookRelationships}` +
        `<Relationship Id="rId4" Type="${OFFICE_REL_NS}/styles" Target="styles.xml"/>` +
        '</Relationships>',
    },
    {
      name: 'xl/styles.xml',
      data:
        `${XML_HEADER}<styleSheet xmlns="${MAIN_NS}">` +
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>' +
        '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
        '<fills count="2"><fill><patternFill patternType="none"/></fill>' +
        '<fill><patternFill patternType="gray125"/></fill></fills>' +
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        '</styleSheet>',
    },
  ];

  for (const part of worksheetParts) {
    files.push({
      name: `xl/worksheets/sheet${part.index}.xml`,
      data: part.sheetXml,
    });

    if (part.worksheetRelationships) {
      files.push({
        name: `xl/worksheets/_rels/sheet${part.index}.xml.rels`,
        data: part.worksheetRelationships,
      });
    }

    if (part.drawingXml) {
      files.push({
        name: `xl/drawings/drawing${part.index}.xml`,
        data: part.drawingXml,
      });
      files.push({
        name: `xl/drawings/_rels/drawing${part.index}.xml.rels`,
        data: part.drawingRelationships,
      });
    }
  }

  for (const image of mediaFiles) {
    files.push({
      name: `xl/media/image${image.mediaId}.jpg`,
      data: image.data,
    });
  }

  return zip(files);
}

module.exports = { buildWorkbook, day };
