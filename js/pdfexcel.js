'use strict';

/**
 * PDF → Excel con tablas bien separadas y formateadas.
 *
 *  1. Agrupa el texto de cada página en líneas y fragmentos (sin juntar columnas vecinas).
 *  2. Las líneas con números y varios fragmentos son filas de la tabla: de ellas salen las columnas.
 *  3. Los títulos de columna (aunque ocupen varias líneas) se unen en una sola fila de cabecera.
 *  4. Las líneas de continuación («SKU: …», «Lote: …», el resto de una descripción) se unen a su fila.
 *  5. Cada columna recibe un único tipo (texto, número o fecha), un único formato y una alineación.
 *  6. Se escribe con ExcelJS: cabecera en negrita con fondo, bordes, anchos y panel inmovilizado.
 */
const PdfExcel = (() => {
  const isNum = (t) => { const p = parseCell(t); return !!p && typeof p.v === 'number'; };

  /* ── 1. líneas y fragmentos de una página ── */
  async function pageLines(page) {
    const tc = await page.getTextContent();
    const items = [];
    for (const it of tc.items) {
      const s = (it.str || '').replace(/\s+/g, ' ').trim();
      if (!s) continue;
      const [a, b, c, d, e, f] = it.transform;
      const size = Math.hypot(c, d) || 10;
      if (Math.abs(b) > Math.abs(a) * 0.2) continue; // texto girado (márgenes verticales de registro)
      items.push({ x: e, y: f, w: it.width, s, size });
    }
    items.sort((p, q) => q.y - p.y || p.x - q.x);
    const lines = [];
    for (const it of items) {
      const l = lines[lines.length - 1];
      if (l && Math.abs(l.y - it.y) <= Math.max(1.5, Math.min(l.size, it.size) * 0.45)) { l.items.push(it); l.size = Math.max(l.size, it.size); }
      else lines.push({ y: it.y, size: it.size, items: [it] });
    }
    for (const l of lines) {
      l.items.sort((p, q) => p.x - q.x);
      const segs = [];
      for (const it of l.items) {
        const last = segs[segs.length - 1];
        const gap = last ? it.x - last.x1 : Infinity;
        // solo se juntan fragmentos de una misma palabra o frase (hueco pequeño)
        // dos números pegados («51,000» y «2») son columnas distintas aunque estén muy juntos
        const twoNums = last && gap > it.size * 0.12 && /^-?[\d.]+,\d+$|^-?[\d,]+\.\d+$/.test(last.text.trim()) && /^-?[\d.,]+%?$/.test(it.s.trim());
        if (last && gap < it.size * 0.4 && !twoNums) {
          last.text += (gap > it.size * 0.12 && !/\s$/.test(last.text) ? ' ' : '') + it.s;
          last.x1 = Math.max(last.x1, it.x + it.w);
        } else segs.push({ x0: it.x, x1: it.x + it.w, text: it.s });
      }
      // un mismo fragmento con dos números («51,000 2»: precio y código de IVA) se separa
      l.segs = segs.flatMap((sg) => {
        const m = sg.text.match(/^(-?[\d.]*\d,\d+|-?[\d,]*\d\.\d+) (\d{1,3}%?)$/);
        if (!m) return [sg];
        const w = (sg.x1 - sg.x0) / sg.text.length;
        return [{ x0: sg.x0, x1: sg.x0 + w * m[1].length, text: m[1] }, { x0: sg.x1 - w * m[2].length, x1: sg.x1, text: m[2] }];
      });
      l.hasNum = segs.some((s) => isNum(s.text));
    }
    return lines;
  }

  /* ── 2-4. estructura de la página: filas con su tipo ── */
  function pageStructure(lines) {
    // la tabla es el bloque más largo de líneas de producto seguidas (3+ columnas con números);
    // así no se confunden con la cabecera de la factura (fecha, número, cliente…)
    const isRowLine = (l, min) => l.segs.length >= min && l.hasNum;
    let strong = lines.map((l, i) => (isRowLine(l, 3) ? i : -1)).filter((i) => i >= 0);
    if (strong.length < 2) {
      // tabla de dos columnas: al menos 3 filas con el número alineado (si no, son totales sueltos)
      const groups = {};
      lines.forEach((l, i) => {
        if (!isRowLine(l, 2)) return;
        const n = [...l.segs].reverse().find((sg) => isNum(sg.text));
        const k = Math.round(n.x1 / 4);
        (groups[k] = groups[k] || []).push(i);
      });
      const g = Object.values(groups).reduce((a, b) => (b.length > a.length ? b : a), []);
      strong = g.length >= 3 ? g.sort((a, b) => a - b) : [];
    }
    // separación típica entre filas del documento (hay facturas con filas muy espaciadas)
    const gaps = strong.slice(1).map((i, k) => lines[strong[k]].y - lines[i].y).sort((a, b) => a - b);
    const medGap = gaps.length ? gaps[Math.floor(gaps.length / 2)] : 0;
    const runs = [];
    for (const i of strong) {
      const run = runs[runs.length - 1];
      if (run && lines[run[run.length - 1]].y - lines[i].y <= Math.max(Math.max(lines[i].size, 8) * 4.5, medGap * 2.2)) run.push(i);
      else runs.push([i]);
    }
    const best = runs.reduce((a, r) => (r.length > a.length ? r : a), []);
    const dataIdx = best.length >= 2
      ? lines.map((l, i) => (i >= best[0] && i <= best[best.length - 1] && isRowLine(l, 2) ? i : -1)).filter((i) => i >= 0)
      : [];
    if (dataIdx.length < 2) {
      // sin tabla: cada línea en una fila, cada fragmento en su columna según dónde empieza
      const cols = [];
      const xs = lines.flatMap((l) => l.segs.map((s) => s.x0)).sort((a, b) => a - b);
      for (const x of xs) { const c = cols[cols.length - 1]; if (c && x - c.x0 < 14) c.x1 = Math.max(c.x1, x); else cols.push({ x0: x, x1: x }); }
      const colOf = (s) => { let k = 0; cols.forEach((c, j) => { if (c.x0 <= s.x0 + 4) k = j; }); return k; };
      return { nCols: Math.max(1, cols.length), rows: lines.map((l) => ({ kind: 'free', cells: place(l, colOf, Math.max(1, cols.length)) })), header: null, hasTable: false, summary: summaryRows(lines) };
    }
    const F = dataIdx[0], L = dataIdx[dataIdx.length - 1];
    const dataLines = dataIdx.map((i) => lines[i]);

    // columnas: zonas horizontales ocupadas por los fragmentos de las filas de datos
    // (también las líneas sueltas dentro de la tabla: fechas, nº de albarán… marcan sus propias columnas)
    const all = lines.slice(F, L + 1).flatMap((l) => l.segs);
    const minX = Math.floor(Math.min(...all.map((s) => s.x0)));
    const maxX = Math.ceil(Math.max(...all.map((s) => s.x1)));
    const cover = new Uint16Array(maxX - minX + 3);
    for (const s of all) for (let x = Math.floor(s.x0); x <= Math.ceil(s.x1); x++) cover[x - minX]++;
    const need = dataLines.length >= 6 ? 2 : 1;
    let cols = [];
    let start = -1;
    for (let x = 0; x <= cover.length; x++) {
      const on = x < cover.length && cover[x] >= need;
      if (on && start < 0) start = x;
      if (!on && start >= 0) { cols.push({ x0: start + minX, x1: x - 1 + minX }); start = -1; }
    }
    cols = cols.reduce((acc, c) => { const l = acc[acc.length - 1]; if (l && c.x0 - l.x1 < 2.5) l.x1 = c.x1; else acc.push(c); return acc; }, []);
    if (!cols.length) cols = [{ x0: minX, x1: maxX }];
    // texto de la tabla que no cae en ninguna columna (p. ej. la fecha de cada albarán): columna propia
    for (const sg of all) {
      if (cols.some((c) => Math.min(sg.x1, c.x1) - Math.max(sg.x0, c.x0) > 0)) continue;
      const near = cols.find((c) => c.extra && sg.x0 <= c.x1 + 3 && sg.x1 >= c.x0 - 3);
      if (near) { near.x0 = Math.min(near.x0, sg.x0); near.x1 = Math.max(near.x1, sg.x1); }
      else cols.push({ x0: sg.x0, x1: sg.x1, extra: true });
    }
    cols.sort((a, b) => a.x0 - b.x0);
    const nCols = cols.length;
    const colOf = (s) => {
      let best = -1, bestOv = 0;
      cols.forEach((k, j) => { const ov = Math.min(s.x1, k.x1) - Math.max(s.x0, k.x0); if (ov > bestOv) { bestOv = ov; best = j; } });
      if (best >= 0) return best;
      let d = Infinity;
      cols.forEach((k, j) => { const dist = Math.min(Math.abs(s.x0 - k.x1), Math.abs(s.x1 - k.x0)); if (dist < d) { d = dist; best = j; } });
      return best;
    };
    const colOfStart = (s) => { let k = 0; cols.forEach((c, j) => { if (c.x0 <= s.x0 + 4) k = j; }); return k; };

    // cabecera: la línea de títulos con más columnas por encima de la tabla (puede haber
    // líneas de texto entre ella y la primera fila, y títulos partidos en dos líneas)
    const isTitle = (l) => !l.segs.some((s) => /\d/.test(s.text) && !/[a-záéíóúñ]{2}/i.test(s.text));
    const headerIdx = [];
    let hBest = -1;
    for (let k = F - 1, seen = 0; k >= 0 && seen < 14; k--, seen++) {
      const l = lines[k];
      if (l.y - lines[F].y > Math.max(lines[F].size, 8) * 30) break;
      if (!isTitle(l)) { if (l.segs.length >= 3) break; continue; }
      const nc = new Set(l.segs.map(colOf)).size;
      if (nc >= Math.max(3, Math.ceil(nCols * 0.5)) && (hBest < 0 || nc > new Set(lines[hBest].segs.map(colOf)).size)) hBest = k;
    }
    if (hBest >= 0) {
      headerIdx.push(hBest);
      const near = (a, b) => Math.abs(lines[a].y - lines[b].y) <= Math.max(lines[a].size, lines[b].size) * 1.6;
      for (let k = hBest - 1; k >= 0 && near(k, k + 1) && isTitle(lines[k]) && lines[k].segs.length >= 1 && headerIdx.length < 6; k--) headerIdx.unshift(k);
      for (let k = hBest + 1; k < F && near(k, k - 1) && isTitle(lines[k]) && lines[k].segs.length >= 1 && headerIdx.length < 6; k++) headerIdx.push(k);
    }
    let prevY = lines[F].y;
    for (let k = F - 1; hBest < 0 && k >= 0 && headerIdx.length < 4; k--) {
      const l = lines[k];
      if (l.y - prevY > Math.max(l.size, lines[F].size) * 3.6) break;
      if (l.hasNum && !l.segs.every((s) => /[a-záéíóúñ]/i.test(s.text))) break;
      if (l.segs.length < 2) break; // una cabecera de tabla tiene varias columnas
      headerIdx.unshift(k);
      prevY = l.y;
    }
    // cabeceras de una sola palabra suelta muy por encima (títulos de la factura) no cuentan
    while (hBest < 0 && headerIdx.length > 1 && lines[headerIdx[0]].segs.length === 1 && lines[headerIdx[1]].segs.length > 2) headerIdx.shift();
    // sin cabecera de texto: la línea pegada justo encima de la primera fila puede ser parte de ella
    let pre = F;
    while (!headerIdx.length && pre > 0 && F - pre < 2 && !lines[pre - 1].hasNum
      && lines[pre - 1].y - lines[pre].y <= lines[pre].size * 1.2 && colOf(lines[pre - 1].segs[0]) > 0) pre--;
    const H0 = headerIdx.length ? headerIdx[0] : pre;

    const rows = [];
    for (let i = 0; i < H0; i++) rows.push({ kind: 'free', cells: place(lines[i], colOfStart, nCols) });
    let header = null;
    if (headerIdx.length) {
      const cells = Array(nCols).fill(null);
      for (const k of headerIdx) for (const s of lines[k].segs) { const c = colOf(s); cells[c] = cells[c] ? `${cells[c]} ${s.text}` : s.text; }
      header = { kind: 'header', cells };
      rows.push(header);
    }
    const HE = headerIdx.length ? headerIdx[headerIdx.length - 1] + 1 : pre;
    const segCounts = dataLines.map((l) => l.segs.length).sort((a, b) => a - b);
    const medSegs = segCounts[Math.floor(segCounts.length / 2)];
    const dataSet = new Set(dataIdx);
    let prev = null;
    let pending = [];
    for (let i = HE; i <= L; i++) {
      const l = lines[i];
      let isData = i >= F && dataSet.has(i);
      const firstCol = colOf(l.segs[0]);
      const close = prev && prev.y - l.y <= Math.max(prev.size, l.size) * 1.9;
      // línea con muy pocas columnas pegada a la anterior (SKU, «00», «Box»…): es continuación
      if (isData && close && firstCol > 0 && l.segs.length <= Math.max(2, medSegs * 0.4)) isData = false;
      if (!isData && firstCol > 0) {
        // ¿pertenece a la fila siguiente? (descripción de dos líneas centrada respecto a la fila)
        let n = i + 1; while (n <= L && !dataSet.has(n)) n++;
        const dNext = n <= L ? l.y - lines[n].y : Infinity;
        const dPrev = prev ? prev.y - l.y : Infinity;
        if (dNext <= Math.max(l.size, lines[n] ? lines[n].size : 0) * 1.9 && dNext < dPrev * 0.8
            && lines.slice(i + 1, n).every((m) => !m.hasNum && m.segs.length <= 2)
            // a la izquierda de donde empieza la fila es un título de grupo («KEFIR S/C»), no parte de ella
            && firstCol >= colOf(lines[n].segs[0])) { pending.push(l); continue; }
      }
      if (!isData && prev && close && firstCol > 0) {
        // continuación de la fila anterior (descripción en varias líneas, SKU, lote, unidades…)
        for (const s of l.segs) {
          const c = colOf(s);
          const before = prev.row.cells[c];
          if (before && isNum(before) && /^\d+$/.test(s.text)) prev.row.cells[c] = before + s.text; // número partido en dos líneas
          else if (before && isNum(before)) { const d = prev.textCol; prev.row.cells[d] = prev.row.cells[d] ? `${prev.row.cells[d]} · ${s.text}` : s.text; }
          else prev.row.cells[c] = before ? `${before} ${s.text}` : s.text;
        }
        prev.y = l.y;
        continue;
      }
      const row = { kind: isData ? 'data' : (l.segs.length === 1 ? 'section' : 'text'), cells: place(l, colOf, nCols) };
      if (pending.length) {
        const textCol0 = (() => { let t = 0, len = -1; row.cells.forEach((v, c) => { if (v && !isNum(v) && v.length > len) { len = v.length; t = c; } }); return t; })();
        for (const pl of [...pending].reverse()) for (const s of [...pl.segs].reverse()) {
          let c = colOf(s); if (row.cells[c] && isNum(row.cells[c])) c = textCol0;
          row.cells[c] = row.cells[c] ? `${s.text} ${row.cells[c]}` : s.text;
        }
        pending = [];
      }
      rows.push(row);
      if (isData) {
        // columna de texto principal de la fila (para colgar las unidades sueltas)
        let textCol = 0, len = -1;
        row.cells.forEach((v, c) => { if (v && !isNum(v) && v.length > len) { len = v.length; textCol = c; } });
        prev = { row, y: l.y, size: l.size, textCol };
      } else prev = null;
    }
    for (let i = L + 1; i < lines.length; i++) rows.push({ kind: 'free', cells: place(lines[i], colOfStart, nCols) });
    // sin títulos en texto: pista para leerlos con OCR (a veces son una imagen)
    const ocrHint = header ? null : { yFirst: lines[H0].y + lines[H0].size, size: lines[F].size, colOf, lineYs: lines.map((l) => l.y) };
    return { nCols, rows, header, hasTable: true, summary: summaryRows(lines.slice(L + 1)), ocrHint };
  }

  /* ── totales y resumen de la factura (debajo de la tabla) ── */
  // pies de página, datos registrales, teléfonos… no son totales
  const NOISE = /p[áa]g(ina)?\b|\bpage\b|iban|swift|\bbic\b|tel[ée]?f|\btel\.|\bfax|m[óo]vil|mobil|c\.?i\.?f\b|n\.?i\.?f\b|registr|\breg\.|\bhoja\b|\btomo\b|folio|inscr|www\.|@|sitz|amtsgericht|steuer|handelsreg|lopd|protecci[óo]n de datos/i;
  function summaryRows(lines) {
    const out = [];
    const numOf = (t) => { const p = parseCell(t); return p && typeof p.v === 'number' ? p : null; };
    const isTextLine = (l) => l.segs.every((sg) => !numOf(sg.text) && /[a-záéíóúñ%]/i.test(sg.text)) && !l.segs.some((sg) => NOISE.test(sg.text));
    // títulos de una cuadrícula de totales: las líneas de texto seguidas justo encima
    const headerAbove = (i) => {
      const hs = [];
      for (let k = i - 1; k >= 0 && hs.length < 6; k--) {
        const below = hs.length ? hs[0] : lines[i];
        if (lines[k].y - below.y > Math.max(lines[k].size, below.size) * (hs.length ? 1.8 : 2.6)) break;
        if (!isTextLine(lines[k])) break;
        hs.unshift(lines[k]);
      }
      return hs;
    };
    // título de un número: lo que tiene encima en cada línea de títulos (y, por arriba, el título que agrupa)
    const labelFor = (hs, n) => {
      const parts = Array(hs.length).fill(null);
      let top = hs.length;
      hs.forEach((h, j) => {
        const hit = h.segs.filter((sg) => Math.min(n.x1 + 4, sg.x1) - Math.max(n.x0 - 4, sg.x0) > 0);
        if (hit.length) { parts[j] = hit.map((sg) => sg.text).join(' '); top = Math.min(top, j); }
      });
      if (top === hs.length) return '';
      const cx = (n.x0 + n.x1) / 2;
      for (let j = 0; j < top; j++) {
        const near = hs[j].segs.map((sg) => ({ sg, d: Math.abs((sg.x0 + sg.x1) / 2 - cx) })).sort((p, q) => p.d - q.d)[0];
        if (near && near.d < 45) parts[j] = near.sg.text;
      }
      return parts.filter(Boolean).join(' ');
    };
    let grid = null;
    for (let i = 0; i < lines.length; i++) {
      const l = lines[i];
      if (l.segs.some((sg) => NOISE.test(sg.text))) { grid = null; continue; }
      const nums = l.segs.filter((sg) => numOf(sg.text));
      if (!nums.length) { if (!isTextLine(l)) grid = null; continue; }
      const texts = l.segs.filter((sg) => !numOf(sg.text) && /[a-záéíóúñ]/i.test(sg.text));
      // ¿sigue la cuadrícula de la línea anterior?
      if (grid && grid.last.y - l.y <= Math.max(grid.last.size, l.size) * 2.2 && nums.length >= 1 && texts.length <= 1) {
        grid.rows.push(l); grid.last = l; continue;
      }
      grid = null;
      const hs = headerAbove(i);
      const labelled = hs.length ? nums.filter((n) => labelFor(hs, n)).length : 0;
      // número con su título a la izquierda («TOTAL FACTURA: 4.536,21»)
      const left = (n) => { const t = texts.filter((sg) => sg.x1 <= n.x0 + 1 && n.x0 - sg.x1 < 150); return t.length ? t[t.length - 1].text : ''; };
      if (nums.length === 1 && left(nums[0])) { out.push({ kind: 'sum', cells: [left(nums[0]), nums[0].text] }); continue; }
      if (hs.length && labelled >= Math.max(1, nums.length / 2)) {
        grid = { hs, rows: [l], last: l };
        out.push({ kind: 'grid', grid });
        continue;
      }
      if (nums.length >= 3) { out.push({ kind: 'sumrow', cells: [texts.map((t) => t.text).join(' '), ...nums.map((n) => n.text)] }); continue; }
      for (const n of nums) if (left(n)) out.push({ kind: 'sum', cells: [left(n), n.text] });
    }
    // cada cuadrícula: una fila de títulos y una fila por línea de valores
    const rows = [];
    for (const r of out) {
      if (r.kind !== 'grid') { rows.push(r); continue; }
      const { hs, rows: gl } = r.grid;
      const cols = [];
      for (const l of gl) for (const sg of l.segs) {
        const c = cols.find((k) => Math.min(sg.x1, k.x1) - Math.max(sg.x0, k.x0) > -2);
        if (c) { c.x0 = Math.min(c.x0, sg.x0); c.x1 = Math.max(c.x1, sg.x1); } else cols.push({ x0: sg.x0, x1: sg.x1 });
      }
      cols.sort((p, q) => p.x0 - q.x0);
      const labels = cols.map((k) => labelFor(hs, k));
      if (gl.length === 1 && cols.length === 1) { if (labels[0]) rows.push({ kind: 'sum', cells: [labels[0], gl[0].segs[0].text] }); continue; }
      rows.push({ kind: 'sumhead', cells: labels });
      for (const l of gl) {
        const cells = Array(cols.length).fill(null);
        for (const sg of l.segs) { const j = cols.findIndex((k) => Math.min(sg.x1, k.x1) - Math.max(sg.x0, k.x0) > -2); cells[j] = cells[j] ? `${cells[j]} ${sg.text}` : sg.text; }
        rows.push({ kind: 'sumrow', cells });
      }
    }
    return rows;
  }
  function summaryBlock(rows) {
    // sin repetir (facturas con el pie copiado en varias páginas)
    const seen = new Set();
    rows = rows.filter((r) => { const k = r.kind + r.cells.join('|'); if (seen.has(k)) return false; seen.add(k); return true; });
    const width = Math.max(2, ...rows.map((r) => r.cells.length));
    const out = [{ kind: 'header', cells: [{ v: 'Resumen', text: 'Resumen' }, ...Array(width - 1).fill(null)] }];
    for (const r of rows) {
      out.push({ kind: r.kind, cells: Array.from({ length: width }, (_, c) => {
        const t = r.cells[c];
        if (t == null || String(t).trim() === '') return null;
        if (r.kind === 'sumhead' || (r.kind === 'sum' && c === 0)) return { v: t, text: t };
        const p = parseCell(t);
        if (p && typeof p.v === 'number') return { v: p.v, z: p.z || (Number.isInteger(p.v) ? undefined : '#,##0.00'), text: t };
        if (p && p.v instanceof Date) return p;
        return { v: t, text: t };
      }) });
    }
    return { rows: out, meta: Array.from({ length: width }, (_, c) => ({ kind: 'text', align: c ? 'right' : 'left' })), summary: true };
  }


  function place(line, colOf, nCols) {
    const cells = Array(nCols).fill(null);
    for (const s of line.segs) {
      const c = Math.min(nCols - 1, colOf(s));
      cells[c] = cells[c] ? `${cells[c]} ${s.text}` : s.text;
    }
    return cells;
  }

  /* ── 5. un tipo, un formato y una alineación por columna ── */
  function typeBlock(rows, nCols, shared) {
    const meta = shared ? shared.slice() : [];
    for (let c = meta.length; c < nCols; c++) {
      const vals = rows.filter((r) => r.kind === 'data' || r.kind === 'text').map((r) => r.cells[c]).filter((v) => v != null && String(v).trim());
      const parsed = vals.map(parseCell);
      const nums = parsed.filter((p) => typeof p.v === 'number');
      const dates = parsed.filter((p) => p.v instanceof Date);
      let kind = 'text';
      if (vals.length && dates.length >= vals.length * 0.7) kind = 'date';
      else if (vals.length && nums.length >= vals.length * 0.6) kind = 'num';
      // códigos de artículo (enteros largos sin formato): texto centrado, no cantidades
      if (kind === 'num' && nums.every((p) => Number.isInteger(p.v) && p.v >= 10000 && /^\d+$/.test(p.text || String(p.v)))
        && vals.every((v) => /^[\w-]+$/.test(String(v).trim()))) kind = 'text';
      // un solo formato por columna: el más frecuente en tipo (€, %, número) con los decimales
      // máximos que aparezcan, para no esconder ninguna cifra
      const fam = (z) => (/%/.test(z) ? '%' : /€|\$|£/.test(z) ? '€' : 'n');
      const decs = (z) => ((z || '').match(/\.(0+)/) || [, ''])[1].length;
      const famCount = {};
      nums.forEach((p) => { if (p.z) famCount[fam(p.z)] = (famCount[fam(p.z)] || 0) + 1; });
      const topFam = Object.entries(famCount).sort((a, b) => b[1] - a[1])[0]?.[0];
      let z;
      if (topFam) {
        const sameFam = nums.filter((p) => p.z && fam(p.z) === topFam);
        z = sameFam.reduce((a, p) => (decs(p.z) > decs(a) ? p.z : a), sameFam[0].z);
        if (topFam === 'n' && nums.some((p) => !Number.isInteger(p.v)) === false && decs(z) === 0) z = '#,##0';
      }
      // los códigos (cortos, sin espacios) se centran; el texto largo, a la izquierda
      const code = kind === 'text' && vals.length && vals.filter((v) => !/\s/.test(String(v).trim()) && String(v).length <= 18).length >= vals.length * 0.8;
      const avg = vals.length ? vals.reduce((a, v) => a + String(v).length, 0) / vals.length : 0;
      meta.push({ kind, z, align: kind === 'num' ? 'right' : kind === 'date' || code || avg <= 4 ? 'center' : 'left' });
    }
    const out = rows.map((r) => ({
      kind: r.kind,
      cells: r.cells.map((v, c) => {
        if (v == null || !String(v).trim()) return null;
        const text = String(v).trim();
        if (r.kind === 'header' || r.kind === 'section') return { v: text, text };
        if (r.kind === 'free') {
          const p = parseCell(text);
          return p && typeof p.v !== 'string' && !/[a-z]{3}/i.test(text) ? p : { v: text, text };
        }
        const m = meta[c];
        const p = parseCell(text);
        if (m.kind === 'num' && p && typeof p.v === 'number') return { v: p.v, z: m.z, text };
        if (m.kind === 'date' && p && p.v instanceof Date) return { v: p.v, z: 'dd/mm/yyyy', text };
        return { v: text, text }; // columna de texto o de códigos: todo como texto
      }),
    }));
    return { rows: out, meta };
  }

  /* ── API: estructura de todo el documento ── */
  async function extract(pdf, progress, { ocr = true } = {}) {
    const pages = [];
    for (let i = 1; i <= pdf.numPages; i++) {
      progress((i - 1) / pdf.numPages, `Analizando la página ${i} de ${pdf.numPages}…`);
      const page = await pdf.getPage(i);
      pages.push(pageStructure(await pageLines(page)));
      page.cleanup();
    }
    // tablas sin títulos en texto: se leen de la imagen con OCR (una vez; las páginas siguientes iguales la comparten)
    pages.ocrUsed = false;
    if (ocr) {
      const sinTitulos = pages.map((p, i) => (p.hasTable && !p.header && p.ocrHint ? i : -1)).filter((i) => i >= 0);
      let found = null;
      for (const i of sinTitulos) {
        const p = pages[i];
        if (!found || found.nCols !== p.nCols) {
          progress(0.95, 'Leyendo los títulos de la tabla (OCR)…');
          try { found = await ocrHeader(pdf, i + 1, p); } catch (e) { console.warn('OCR de títulos', e); found = null; }
          if (!found) continue;
          pages.ocrUsed = true;
        }
        if (found && found.nCols === p.nCols) {
          const header = { kind: 'header', cells: found.cells.slice(), ocr: true };
          const at = p.rows.findIndex((r) => r.kind !== 'free');
          p.rows.splice(at < 0 ? p.rows.length : at, 0, header);
          p.header = header;
        }
      }
      if (ocrWorker) { await ocrWorker.terminate(); ocrWorker = null; }
    }
    return pages;
  }

  /* ── títulos dibujados como imagen: OCR solo de la franja de encima de la tabla ── */
  let ocrWorker = null;
  async function ocrHeader(pdf, num, p) {
    const { yFirst, size, colOf, lineYs } = p.ocrHint;
    const page = await pdf.getPage(num);
    const scale = 3;
    const vp = page.getViewport({ scale });
    page.cleanup();
    // franja: hasta 160 puntos por encima de la primera fila de la tabla
    const [, yTopPx] = vp.convertToViewportPoint(0, yFirst + 160);
    const [, yBotPx] = vp.convertToViewportPoint(0, yFirst + 1);
    const top = Math.max(0, Math.floor(Math.min(yTopPx, yBotPx)));
    const bottom = Math.min(Math.floor(vp.height), Math.ceil(Math.max(yTopPx, yBotPx)));
    if (bottom - top < 10) return null;
    const { canvas } = await U.render(pdf, num, { scale });
    const band = document.createElement('canvas');
    band.width = canvas.width;
    band.height = bottom - top;
    band.getContext('2d').drawImage(canvas, 0, top, canvas.width, band.height, 0, 0, canvas.width, band.height);
    canvas.width = canvas.height = 0;
    if (!ocrWorker) {
      await U.loadScript('vendor/tesseract.min.js');
      ocrWorker = await Tesseract.createWorker('spa', 1);
    }
    const { data } = await ocrWorker.recognize(band, {}, { blocks: true });
    band.width = band.height = 0;
    let best = null;
    for (const b of data.blocks || []) for (const par of b.paragraphs) for (const line of par.lines) {
      const words = line.words.filter((w) => w.confidence >= 45 && /[A-Za-zÁÉÍÓÚÑáéíóúñ]/.test(w.text));
      if (!words.length) continue;
      const segs = words.map((w) => {
        const [x0, y0] = vp.convertToPdfPoint(w.bbox.x0, w.bbox.y0 + top);
        const [x1, y1] = vp.convertToPdfPoint(w.bbox.x1, w.bbox.y1 + top);
        return { x0: Math.min(x0, x1), x1: Math.max(x0, x1), y: (y0 + y1) / 2, text: w.text.trim() };
      });
      const y = segs.reduce((a, sg) => a + sg.y, 0) / segs.length;
      if (lineYs.some((ly) => Math.abs(ly - y) < size * 0.8)) continue; // ese texto ya estaba en el PDF
      const cols = new Set(segs.map(colOf));
      if (cols.size < Math.max(3, Math.ceil(p.nCols * 0.5))) continue;
      if (!best || cols.size > best.cols || (cols.size === best.cols && y < best.y)) best = { segs, cols: cols.size, y };
    }
    if (!best) return null;
    const cells = Array(p.nCols).fill(null);
    for (const sg of best.segs) { const c = Math.min(p.nCols - 1, colOf(sg)); cells[c] = cells[c] ? `${cells[c]} ${sg.text}` : sg.text; }
    // letras espaciadas («C O N C E P T O») → «CONCEPTO»
    return { nCols: p.nCols, cells: cells.map((c) => (c && /^(\S ){3,}\S$/.test(c) ? c.replace(/ /g, '') : c)) };
  }

  /** Agrupa las páginas en hojas según las opciones y da tipo a cada columna. */
  function assemble(pages, { layout, tablesOnly }) {
    const norm = (h) => (h ? h.cells.map((c) => String(c || '').toLowerCase().replace(/\s+/g, ' ').trim()).join('|') : '');
    const tableRows = (p) => p.rows.filter((r) => r.kind !== 'free');
    // misma cabecera aunque alguna palabra caiga en la columna de al lado (p. ej. «u.v.»):
    // mismas palabras en total, o casi todas las celdas iguales
    const cellNorm = (c) => String(c || '').toLowerCase().replace(/\s+/g, ' ').trim();
    const words = (h) => h.cells.flatMap((c) => cellNorm(c).split(' ').filter(Boolean)).sort().join(' ');
    const sameHeader = (a, b) => {
      if (!a || !b) return false;
      if (norm(a) === norm(b) || words(a) === words(b)) return true;
      const eq = a.cells.filter((c, i) => cellNorm(c) === cellNorm(b.cells[i])).length;
      return eq >= Math.max(a.cells.length, b.cells.length) * 0.75;
    };
    if (layout !== 'one') {
      return pages.map((p, i) => {
        const rows = tablesOnly ? tableRows(p) : p.rows;
        const blocks = [typeBlock(rows, p.nCols)];
        if (tablesOnly && p.hasTable && p.summary.length) blocks.push(summaryBlock(p.summary));
        return { name: `Página ${i + 1}`, blocks, nCols: p.nCols };
      }).filter((s) => s.blocks[0].rows.length);
    }
    // resumen: lo que hay debajo de la última tabla y en las páginas sin tabla que la siguen
    let summary = [];
    let seenTable = false;
    for (const p of pages) {
      if (p.hasTable) { summary = p.summary.slice(); seenTable = true; } else if (seenTable) summary.push(...p.summary);
    }
    // una sola hoja: si las tablas de las páginas tienen la misma cabecera, se unen en una sola tabla
    const blocks = [];
    let current = null;
    for (const p of pages) {
      if (tablesOnly) {
        const rows = tableRows(p);
        if (!rows.length) continue;
        // misma cabecera (o páginas sin cabecera con las mismas columnas): continúa la misma tabla
        if (current && current.nCols === p.nCols && (!p.header || sameHeader(current.header, p.header))) {
          current.rows.push(...rows.filter((r) => r.kind !== 'header'));
        } else {
          current = { header: p.header, nCols: p.nCols, rows: rows.slice() };
          blocks.push(current);
        }
      } else {
        blocks.push({ header: p.header, nCols: p.nCols, rows: p.rows });
      }
    }
    const nCols = Math.max(1, ...blocks.map((b) => b.nCols));
    // las tablas con las mismas columnas comparten tipo, formato y alineación
    const sharedMeta = {};
    for (const b of blocks) if (!sharedMeta[b.nCols]) {
      sharedMeta[b.nCols] = typeBlock(blocks.filter((o) => o.nCols === b.nCols).flatMap((o) => o.rows), b.nCols).meta;
    }
    const typed = blocks.map((b) => typeBlock(b.rows, b.nCols, sharedMeta[b.nCols]));
    if (tablesOnly && typed.length && summary.length) typed.push(summaryBlock(summary));
    return [{ name: tablesOnly ? 'Tabla' : 'PDF', blocks: typed, nCols: Math.max(nCols, ...typed.map((b) => b.meta.length)) }];
  }

  /* ── 6. escribir el Excel con formato ── */
  async function toXlsx(sheets) {
    await U.loadScript('vendor/exceljs.min.js');
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Converter';
    wb.created = new Date();
    const thin = { style: 'thin', color: { argb: 'FFBFBFBF' } };
    const border = { top: thin, left: thin, bottom: thin, right: thin };
    const used = new Set();
    for (const sh of sheets) {
      let name = sh.name.replace(/[\\/?*[\]:]/g, ' ').slice(0, 31) || 'Hoja';
      for (let k = 2; used.has(name); k++) name = `${sh.name.slice(0, 27)} (${k})`;
      used.add(name);
      const ws = wb.addWorksheet(name);
      const widths = Array(sh.nCols).fill(6);
      let r = 1;
      let freezeAt = 0;
      let headerCount = 0;
      sh.blocks.forEach((b, bi) => {
        if (bi > 0) r++; // fila en blanco entre bloques
        const width = b.meta.length;
        for (const row of b.rows) {
          const xr = ws.getRow(r);
          const inTable = row.kind !== 'free';
          if (row.kind === 'header' && !b.summary) { headerCount++; if (!freezeAt) freezeAt = r; }
          for (let c = 0; c < (inTable ? width : row.cells.length); c++) {
            const cellData = row.cells[c];
            const cell = xr.getCell(c + 1);
            if (cellData) {
              cell.value = cellData.v;
              if (cellData.z) cell.numFmt = cellData.z;
              const w = Math.min(row.kind === 'free' ? 30 : 50, cellData.text.length + 2);
              if (row.kind !== 'free' || cellData.text.length < 30) widths[c] = Math.max(widths[c], row.kind === 'header' || row.kind === 'sumhead' ? Math.min(w, 22) : row.kind === 'sum' ? Math.min(w, 30) : w);
            }
            if (!inTable) continue;
            cell.border = border;
            if (row.kind === 'header') {
              cell.font = { bold: true };
              cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9D9D9' } };
              cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
            } else if (row.kind === 'sum') {
              if (c === 0) cell.font = { bold: true };
              cell.alignment = { horizontal: c === 0 ? 'left' : 'right', vertical: 'middle' };
            } else if (row.kind === 'sumhead') {
              cell.font = { bold: true };
              cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
              cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
            } else if (row.kind === 'sumrow') {
              const v = cellData && cellData.v;
              cell.alignment = { horizontal: typeof v === 'number' ? 'right' : v instanceof Date ? 'center' : 'left', vertical: 'middle' };
            } else if (row.kind === 'section') {
              cell.font = { bold: true };
              if (c === 0 || cellData) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFBDD7EE' } };
              cell.alignment = { horizontal: 'left', vertical: 'middle' };
            } else {
              cell.alignment = { horizontal: b.meta[c].align, vertical: 'middle' };
            }
          }
          r++;
        }
      });
      ws.columns.forEach((col, c) => { col.width = widths[c] ?? 10; });
      for (let c = 0; c < sh.nCols; c++) ws.getColumn(c + 1).width = widths[c];
      // un solo encabezado de tabla en la hoja: queda fijo al desplazarse
      if (headerCount === 1 && freezeAt) ws.views = [{ state: 'frozen', ySplit: freezeAt }];
    }
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  return { extract, assemble, toXlsx, pageStructure, pageLines, typeBlock };
})();
