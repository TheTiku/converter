'use strict';

/* ════════════════════════════════════════════════════════════════
   Conversiones de Office (básicas), todo en el navegador:
   Word/Excel/PowerPoint → PDF y PDF → Word/Excel/PowerPoint.
   Word → docx.js · PowerPoint → pptx.js · PDF → Word/PowerPoint → pdfconv.js
   ════════════════════════════════════════════════════════════════ */

const LIBS = {
  xlsx: 'vendor/xlsx.full.min.js',
  pptx: 'vendor/pptxgen.bundle.js',
};

Object.assign(ICONS, {
  word: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/><path d="m8 12 1.3 6L12 13l2.7 5L16 12"/>',
  excel: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/><path d="m9 12 6 6M15 12l-6 6"/>',
  ppt: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/><path d="M10 18v-6h2.5a2 2 0 0 1 0 4H10"/>',
});

const ACCEPT = {
  word: { exts: ['docx'], label: 'documento Word (.docx)', badge: 'DOCX', color: '#2b579a' },
  excel: { exts: ['xlsx', 'xls', 'xlsm', 'ods', 'csv'], label: 'hoja de cálculo (Excel, ODS o CSV)', badge: 'XLS', color: '#217346' },
  ppt: { exts: ['pptx'], label: 'presentación PowerPoint (.pptx)', badge: 'PPTX', color: '#c43e1c' },
};

/* ───────────── Excel → PDF ───────────── */

async function excelToPdf(bytes, opts, progress) {
  progress(0.05, 'Leyendo la hoja de cálculo…');
  await U.loadScript(LIBS.xlsx);
  let wb;
  try {
    wb = XLSX.read(bytes, { type: 'array', cellDates: true });
  } catch (_) {
    throw new Error('No se pudo leer la hoja de cálculo.');
  }
  const doc = await PDFLib.PDFDocument.create();
  const bank = FontBank.forDoc(doc);
  await bank.prepare(['Calibri']);
  const fonts = { '': await bank.get('Calibri', false, false), b: await bank.get('Calibri', true, false) };
  const A4 = [595.28, 841.89];
  const m = 36;
  const isNum = (s) => /^[-+(]?[€$£]?\s?[\d.,\s]+%?\)?\s?[€$£]?$/.test(s) && /\d/.test(s);
  let sheetsDone = 0;

  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    let rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '', blankrows: true });
    rows = rows.map((r) => r.map((c) => String(c ?? '')));
    while (rows.length && rows[rows.length - 1].every((c) => !c.trim())) rows.pop();
    if (!rows.length) continue;
    let nCols = Math.max(...rows.map((r) => r.length));
    while (nCols > 0 && rows.every((r) => !(r[nCols - 1] || '').trim())) nCols--;
    if (!nCols) continue;
    sheetsDone++;

    const size = 9;
    const widths = Array.from({ length: nCols }, (_, j) => {
      const w = Math.max(...rows.map((r, i) => (() => { const f = fonts[i === 0 && opts.header ? 'b' : '']; return f.widthOfTextAtSize(cleanText(r[j] || '', f), size); })()));
      return Math.min(Math.max(w + 10, 28), 220);
    });
    const total = widths.reduce((a, b) => a + b, 0);
    const landscape = opts.orient === 'landscape' || (opts.orient === 'auto' && total > A4[0] - m * 2);
    const [PW, PH] = landscape ? [A4[1], A4[0]] : A4;
    const cw = PW - m * 2;
    const k = Math.min(1, cw / total);
    const fs = Math.max(4, size * k);
    const ws2 = widths.map((w) => w * k);
    const rh = fs * 1.7;

    let page, y;
    const newPage = (first) => {
      page = doc.addPage([PW, PH]);
      y = PH - m;
      if (first && wb.SheetNames.length > 1) {
        page.drawText(cleanText(name, fonts.b), { x: m, y: y - 12, size: 12, font: fonts.b });
        y -= 24;
      }
      if (!first && opts.header) drawRow(rows[0], true);
    };
    const fit = (t, font, w) => {
      t = cleanText(t, font);
      if (font.widthOfTextAtSize(t, fs) <= w) return t;
      while (t && font.widthOfTextAtSize(t + '…', fs) > w) t = t.slice(0, -1);
      return t + '…';
    };
    const drawRow = (r, head) => {
      let x = m;
      const font = head ? fonts.b : fonts[''];
      for (let j = 0; j < nCols; j++) {
        const w = ws2[j];
        if (opts.grid || head) {
          page.drawRectangle({
            x, y: y - rh, width: w, height: rh,
            borderWidth: opts.grid ? 0.4 : 0, borderColor: PDFLib.rgb(0.75, 0.75, 0.8),
            color: head ? PDFLib.rgb(0.93, 0.95, 0.93) : undefined,
          });
        }
        const t = fit(r[j] || '', font, w - 6);
        if (t) {
          const tw = font.widthOfTextAtSize(t, fs);
          const tx = !head && isNum(t) ? x + w - 3 - tw : x + 3;
          page.drawText(t, { x: tx, y: y - rh / 2 - fs * 0.35, size: fs, font, color: PDFLib.rgb(0.1, 0.1, 0.12) });
        }
        x += w;
      }
      y -= rh;
    };
    newPage(true);
    rows.forEach((r, i) => {
      if (y - rh < m) newPage(false);
      drawRow(r, i === 0 && opts.header);
    });
    progress(sheetsDone / wb.SheetNames.length, `Hoja «${name}» lista…`);
  }
  if (!sheetsDone) throw new Error('La hoja de cálculo está vacía.');
  return doc.save();
}

/* ───────────── PDF → estructura (títulos, párrafos, listas) ───────────── */

async function pdfBlocks(pdf, progress) {
  const lines = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    progress && progress((i - 1) / pdf.numPages, `Leyendo página ${i} de ${pdf.numPages}…`);
    const tc = await (await pdf.getPage(i)).getTextContent();
    let cur = null;
    for (const it of tc.items) {
      if (!it.str && !it.hasEOL) continue;
      const size = Math.round(Math.hypot(it.transform[2], it.transform[3]) * 10) / 10;
      const y = it.transform[5];
      if (!cur || Math.abs(cur.y - y) > Math.max(2, size * 0.5)) {
        if (cur) lines.push(cur);
        cur = { page: i, y, size, text: '', chars: {} };
      }
      cur.text += it.str;
      if (it.str.trim()) cur.chars[size] = (cur.chars[size] || 0) + it.str.length;
      if (it.hasEOL) { lines.push(cur); cur = null; }
    }
    if (cur) lines.push(cur);
  }
  const real = lines.filter((l) => l.text.trim());
  if (!real.length) throw new Error('Este PDF no contiene texto (¿es escaneado? Prueba antes con OCR).');
  const freq = {};
  for (const l of real) {
    const best = Object.entries(l.chars).sort((a, b) => b[1] - a[1])[0];
    if (best) l.size = +best[0];
    freq[l.size] = (freq[l.size] || 0) + l.text.length;
  }
  const body = +Object.entries(freq).sort((a, b) => b[1] - a[1])[0][0];
  const blocks = [];
  let para = null;
  let prev = null;
  const clean = (s) => s.replace(/\s+/g, ' ').replace(/(\w)- (\w)/g, '$1$2').trim();
  const flush = () => { if (para) { blocks.push({ type: 'p', text: clean(para.join(' ')) }); para = null; } };
  for (const l of real) {
    const text = l.text.trim();
    const r = l.size / body;
    const samePage = prev && prev.page === l.page;
    const gap = samePage ? prev.y - l.y : 0;
    if (prev && !samePage) { flush(); blocks.push({ type: 'break' }); }
    const bullet = text.match(/^([•●▪◦‣∙·\-–*]|\d+[.)])\s+(.*)$/);
    const last = blocks[blocks.length - 1];
    if (r >= 1.2 && text.length < 160) {
      flush();
      blocks.push({ type: 'h', level: r >= 1.7 ? 1 : r >= 1.35 ? 2 : 3, text });
    } else if (bullet) {
      flush();
      const ordered = /^\d/.test(bullet[1]);
      blocks.push({ type: 'li', ordered, marker: ordered ? bullet[1].replace(')', '.') : '-', text: bullet[2] });
    } else if (!para && last && last.type === 'li' && samePage && gap < l.size * 1.6) {
      last.text += ' ' + text; // continuación de la viñeta
    } else {
      if (para && gap > l.size * 1.9) flush();
      (para = para || []).push(text);
    }
    prev = l;
  }
  flush();
  return blocks;
}

function blocksToMarkdown(blocks) {
  const out = [];
  for (const b of blocks) {
    if (b.type === 'break') continue;
    const prevLi = out.length && out[out.length - 1].li;
    if (b.type === 'li') {
      if (out.length && !prevLi) out.push({ t: '' });
      out.push({ t: `${b.marker} ${b.text}`, li: true });
    } else {
      if (out.length) out.push({ t: '' });
      out.push({ t: b.type === 'h' ? `${'#'.repeat(b.level)} ${b.text}` : b.text });
    }
  }
  return out.map((o) => o.t).join('\n').replace(/\n{3,}/g, '\n\n').trim() + '\n';
}

/* ───────────── PDF → Excel ───────────── */

/** Interpreta el texto de una celda: número, moneda, porcentaje o fecha (con su formato de Excel). */
function parseCell(text) {
  const t = String(text).trim();
  if (!t) return null;
  // fechas: 05/11/2026, 5-11-26, 2026-11-05
  let m = t.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2}|\d{4})$/);
  if (m) {
    const y = m[3].length === 2 ? 2000 + +m[3] : +m[3];
    const d = new Date(Date.UTC(y, +m[2] - 1, +m[1]));
    if (d.getUTCDate() === +m[1] && d.getUTCMonth() === +m[2] - 1) return { v: d, z: 'dd/mm/yyyy', text: t };
  }
  m = t.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) {
    const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
    if (!isNaN(d)) return { v: d, z: 'dd/mm/yyyy', text: t };
  }
  const cur = /€|\bEUR\b/.test(t) ? '€' : /\$|\bUSD\b/.test(t) ? '$' : /£|\bGBP\b/.test(t) ? '£' : null;
  const pct = /%\s*$/.test(t);
  // códigos con ceros a la izquierda, teléfonos, IBAN… se quedan como texto
  if (!cur && !pct && ((/^0\d/.test(t) && !/[.,]/.test(t)) || /\d\s+\d/.test(t))) return { v: t, text: t };
  // EAN, referencias largas y teléfonos internacionales: texto (si no, Excel los muestra como 5,6E+12)
  if (!cur && !pct && (/^\d{10,}$/.test(t) || /^\+\d{7,}$/.test(t))) return { v: t, text: t };
  let n = t.replace(/€|\bEUR\b|\$|\bUSD\b|£|\bGBP\b|%/g, '').replace(/[\s  ]/g, '');
  let neg = false;
  if (/^\(.*\)$/.test(n)) { neg = true; n = n.slice(1, -1); }
  if (/^[-−–]/.test(n)) { neg = true; n = n.slice(1); } else if (/^\+/.test(n)) n = n.slice(1);
  if (/[-−]$/.test(n)) { neg = true; n = n.slice(0, -1); }
  if (!/^\d[\d.,]*$/.test(n) || n.replace(/\D/g, '').length > 15) return { v: t, text: t };
  let dec = '', thousands = false;
  if (n.includes('.') && n.includes(',')) {
    dec = n.lastIndexOf(',') > n.lastIndexOf('.') ? ',' : '.';
    thousands = true;
  } else if (n.includes(',')) {
    if (/^\d{1,3}(,\d{3}){2,}$/.test(n)) thousands = true; // 1,234,567
    else if (/^\d+,\d+$/.test(n)) dec = ',';
    else return { v: t, text: t };
  } else if (n.includes('.')) {
    if (/^\d{1,3}(\.\d{3})+$/.test(n)) thousands = true; // 1.234 / 1.234.567
    else if (/^\d+\.\d+$/.test(n)) dec = '.';
    else return { v: t, text: t };
  }
  const tsep = dec === ',' ? '.' : dec === '.' ? ',' : thousands ? (n.includes('.') ? '.' : ',') : '';
  const clean = n.split(tsep || '\u0000').join('').replace(dec || '\u0000', '.');
  let v = parseFloat(clean);
  if (isNaN(v)) return { v: t, text: t };
  if (neg) v = -v;
  const decimals = dec ? (n.split(dec).pop().length) : 0;
  const numFmt = `#,##0${decimals ? '.' + '0'.repeat(Math.min(decimals, 4)) : ''}`;
  if (pct) return { v: v / 100, z: decimals ? `0.${'0'.repeat(Math.min(decimals, 4))}%` : '0%', text: t };
  if (cur === '€') return { v, z: `${numFmt} "€"`, text: t };
  if (cur) return { v, z: `"${cur}"${numFmt}`, text: t };
  return { v, z: decimals || thousands ? numFmt : undefined, text: t };
}

/* ───────────── Herramientas ───────────── */

TOOLS.push(
  {
    id: 'word-a-pdf', name: 'Word a PDF', cat: 'convertir', icon: 'word', color: '#2b579a',
    desc: 'Convierte documentos Word (.docx) a PDF manteniendo el diseño.',
    accept: ACCEPT.word, multiple: false, mode: 'files', action: 'Convertir a PDF',
    options: () => `<small class="note">Se conservan estilos, fuentes (con equivalentes libres de las de Office), listas, tablas, imágenes, gráficos, columnas, encabezados y pies de página. Las notas al pie se colocan al final del documento.</small>`,
    async run({ files, progress }) {
      const f = files[0].file;
      const { bytes, skipped, pages } = await Docx.toPdf(await U.bytes(f), progress);
      return {
        files: [{ name: `${U.baseName(f.name)}.pdf`, blob: U.pdfBlob(bytes) }],
        message: `${pages} página${pages === 1 ? '' : 's'}.` + (skipped ? ` ${skipped} imagen(es) en formato EMF/WMF no se han podido incluir.` : ''),
      };
    },
  },
  {
    id: 'excel-a-pdf', name: 'Excel a PDF', cat: 'convertir', icon: 'excel', color: '#217346',
    desc: 'Convierte hojas de cálculo (Excel, ODS, CSV) a PDF ajustadas al ancho de la página.',
    accept: ACCEPT.excel, multiple: false, mode: 'files', action: 'Convertir a PDF',
    options: () => `
      ${select('orient', 'Orientación', [['auto', 'Automática'], ['portrait', 'Vertical'], ['landscape', 'Horizontal']], 'auto')}
      <label class="check"><input type="checkbox" name="header" checked> La primera fila es un encabezado (se repite en cada página)</label>
      <label class="check"><input type="checkbox" name="grid" checked> Mostrar cuadrícula</label>
      <small class="note">Cada hoja empieza en una página nueva. No se conservan colores, celdas combinadas ni gráficos.</small>`,
    async run({ files, opts, progress }) {
      const f = files[0].file;
      const bytes = await excelToPdf(await U.bytes(f), opts, progress);
      return [{ name: `${U.baseName(f.name)}.pdf`, blob: U.pdfBlob(bytes) }];
    },
  },
  {
    id: 'powerpoint-a-pdf', name: 'PowerPoint a PDF', cat: 'convertir', icon: 'ppt', color: '#c43e1c',
    desc: 'Convierte presentaciones PowerPoint (.pptx) a PDF, una diapositiva por página.',
    accept: ACCEPT.ppt, multiple: false, mode: 'files', action: 'Convertir a PDF',
    options: () => `<small class="note">Se conservan fondos, formas, degradados, textos con sus fuentes, viñetas, tablas, imágenes, SmartArt y gráficos. Las animaciones y efectos 3D no se reproducen.</small>`,
    async run({ files, progress }) {
      const f = files[0].file;
      const { bytes, skipped, count } = await Pptx.toPdf(await U.bytes(f), progress);
      return {
        files: [{ name: `${U.baseName(f.name)}.pdf`, blob: U.pdfBlob(bytes) }],
        message: `${count} diapositiva${count > 1 ? 's' : ''} convertida${count > 1 ? 's' : ''}.` + (skipped ? ` ${skipped} imagen(es) en formato no compatible se han omitido.` : ''),
      };
    },
  },
  {
    id: 'pdf-a-word', name: 'PDF a Word', cat: 'convertir', icon: 'word', color: '#1e4e8c',
    desc: 'Convierte un PDF en un documento Word (.docx) editable.',
    accept: 'pdf', multiple: false, mode: 'files', action: 'Convertir a Word',
    options: () => `<small class="note">Se recuperan párrafos, títulos, negritas, cursivas, fuentes, colores, tablas e imágenes. Los diseños muy complejos (varias columnas, cuadros superpuestos) pueden necesitar retoques.</small>`,
    async run({ files, progress }) {
      const f = files[0].file;
      const pdf = await U.pdfJs(await U.bytes(f));
      try {
        return [{ name: `${U.baseName(f.name)}.docx`, blob: await PdfConv.toDocx(pdf, progress) }];
      } finally {
        pdf.destroy();
      }
    },
  },
  {
    id: 'pdf-a-excel', name: 'PDF a Excel', cat: 'convertir', icon: 'excel', color: '#185c37',
    desc: 'Extrae las tablas y datos de un PDF a una hoja de Excel. Con varias facturas, crea además un resumen con todas.',
    accept: 'pdf', multiple: true, mode: 'files', action: 'Convertir a Excel',
    options: () => `
      <div class="field"><label class="lbl">Qué incluir</label>
        ${choice('content', 'tables', 'Solo las tablas', 'Las líneas de productos y los totales, sin direcciones ni textos de la factura', true)}
        ${choice('content', 'all', 'Todo el texto', 'Las tablas y también el resto de la página')}
      </div>
      <div class="field"><label class="lbl">Organización</label>
        ${choice('layout', 'one', 'Todo en una sola hoja', 'Las tablas iguales de todas las páginas se unen en una', true)}
        ${choice('layout', 'pages', 'Una hoja por página', '')}
      </div>
      <small class="note">Puedes añadir varias facturas a la vez: el Excel tendrá una hoja «Facturas» con el proveedor, el nº, la fecha, la base, el IVA y el total de cada una (y si cuadran), y después una hoja por factura. Cada columna tiene un solo formato y alineación. Para PDF escaneados, usa antes OCR.</small>`,
    async run({ files, opts, progress }) {
      const tablesOnly = opts.content !== 'all';
      const many = files.length > 1;
      // hojas de un PDF; si «solo las tablas» no encuentra ninguna, se incluye todo el texto
      const sheetsOf = (pages) => {
        let sh = PdfExcel.assemble(pages, { layout: opts.layout, tablesOnly });
        if (!sh.length || !sh.some((s) => s.blocks.some((b) => b.rows.length))) {
          sh = PdfExcel.assemble(pages, { layout: opts.layout, tablesOnly: false });
          sh.noTables = true;
        }
        return sh;
      };
      const items = [];
      const skipped = [];
      for (let i = 0; i < files.length; i++) {
        const f = files[i].file;
        const pdf = await U.pdfJs(await U.bytes(f));
        let pages;
        try {
          pages = await PdfExcel.extract(pdf, (frac, text) => progress((i + frac) / files.length, many ? `${f.name} (${i + 1} de ${files.length}): ${text}` : text), { supplier: many });
        } finally {
          pdf.destroy();
        }
        if (!pages.some((p) => p.rows.length)) {
          if (!many) throw new Error('Este PDF no contiene texto (¿es escaneado? Prueba antes con OCR).');
          skipped.push(f.name);
          continue;
        }
        items.push({ name: f.name, pages });
      }
      if (!items.length) throw new Error('Ninguno de estos PDF contiene texto (¿son escaneados? Prueba antes con OCR).');
      progress(1, 'Creando el archivo Excel…');

      let sheets;
      const notes = [];
      if (many) {
        sheets = [PdfExcel.invoiceSheet(items)];
        for (const it of items) {
          const base = U.baseName(it.name);
          const sh = sheetsOf(it.pages);
          sh.forEach((s) => { s.name = sh.length > 1 ? `${base} · ${s.name}` : base; });
          sheets.push(...sh);
        }
        const bad = sheets[0].blocks[0].rows.filter((r) => r.kind === 'data' && !/^OK$/.test(r.cells[8]?.v || '')).length;
        notes.push(`${items.length} facturas: una hoja «Facturas» con el resumen de todas y una hoja por factura.`);
        if (bad) notes.push(`Revisa ${bad === 1 ? '1 factura marcada' : `${bad} facturas marcadas`} en la columna «Comprobación».`);
        if (skipped.length) notes.push(`Sin texto (escaneados), no incluidos: ${skipped.join(', ')}.`);
      } else {
        sheets = sheetsOf(items[0].pages);
        const rows = sheets.reduce((a, s) => a + s.blocks.reduce((b, k) => b + k.rows.filter((r) => r.kind === 'data').length, 0), 0);
        notes.push(sheets.noTables ? 'No se ha encontrado ninguna tabla, así que se ha incluido todo el texto.'
          : `${rows} fila${rows === 1 ? '' : 's'} de tabla en ${sheets.length} hoja${sheets.length === 1 ? '' : 's'}.`);
      }
      if (items.some((it) => it.pages.ocrUsed)) notes.push('Algunos títulos venían como imagen y se han leído con OCR: revísalos.');
      const blob = await PdfExcel.toXlsx(sheets);
      const name = many ? 'Facturas.xlsx' : `${U.baseName(items[0].name)}.xlsx`;
      return {
        files: [{ name, blob }],
        message: notes.join(' '),
        // vista previa de la primera hoja; se descarga con el botón, después de verla
        html: PdfExcel.previewHtml(sheets),
        autoDownload: false,
      };
    },
  },
  {
    id: 'pdf-a-powerpoint', name: 'PDF a PowerPoint', cat: 'convertir', icon: 'ppt', color: '#a5361a',
    desc: 'Convierte cada página del PDF en una diapositiva de PowerPoint (.pptx) con texto editable.',
    accept: 'pdf', multiple: false, mode: 'files', action: 'Convertir a PowerPoint',
    options: () => `
      <div class="field"><label class="lbl">Modo</label>
        ${choice('mode', 'edit', 'Texto editable', 'El fondo de la página queda como imagen y el texto, en cuadros editables', true)}
        ${choice('mode', 'image', 'Imagen exacta', 'Cada página es una imagen: idéntica, pero no editable')}
      </div>`,
    async run({ files, opts, progress }) {
      const f = files[0].file;
      const bytes = await U.bytes(f);
      const pdf = await U.pdfJs(bytes);
      try {
        const { blob, note } = await PdfConv.toPptx(pdf, bytes, opts.mode, progress);
        return { files: [{ name: `${U.baseName(f.name)}.pptx`, blob }], message: note };
      } finally {
        pdf.destroy();
      }
    },
  }
);
