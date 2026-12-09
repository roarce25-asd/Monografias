/* ==========================================================================
   Llenado de planillas originales (.xlsx) con ExcelJS.
   Toma la primera página de la plantilla (encabezado + filas vacías), la
   repite tantas veces como haga falta y escribe cada elemento en sus celdas.
   Conserva formato, bordes, celdas combinadas, logo y saltos de página.
   ========================================================================== */
(function (g) {
  const colNum = s => { let n = 0; for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64); return n; };
  const colLet = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const parseRange = r => { const m = r.replace(/\$/g, '').match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/); return m && { c1: colNum(m[1]), r1: +m[2], c2: colNum(m[3]), r2: +m[4] }; };
  const pad = n => String(n).padStart(2, '0');
  const hhmmss = ts => { const d = new Date(ts); return pad(d.getHours()) + pad(d.getMinutes()) + pad(d.getSeconds()); };

  function plainValue(v) {
    if (v && typeof v === 'object' && !(v instanceof Date)) {
      if ('formula' in v || 'sharedFormula' in v) return v.result === undefined ? null : v.result;
    }
    return v;
  }
  function numOrText(v) {
    if (v === '' || v === null || v === undefined) return null;
    const s = String(v).trim();
    if (/^-?\d+([.,]\d+)?$/.test(s)) return Number(s.replace(',', '.'));
    return s;
  }

  /** Valores a escribir para un elemento: lista de [col, filaRelativa, valor] */
  function cellsForItem(type, it, idx) {
    const out = [];
    const put = (x, val) => {
      if (val === null || val === undefined || val === '') return;
      let col, off = 0;
      if (Array.isArray(x)) { col = x[0]; off = x[1] || 0; }
      else { const m = String(x).match(/^([A-Z]+)(\d+)?$/); col = m[1]; if (m[2]) off = +m[2] - type.first; }
      out.push([col, off, val]);
    };
    for (const f of type.fields) {
      if (!f.k) continue;
      const v = it[f.k];
      switch (f.t) {
        case 'dm': if (v) put(f.x, String(v).trim()); break;
        case 'num': { const n = numOrText(v); put(f.x, (f.pct && typeof n === 'number') ? n / 100 : n); break; }
        case 'text': case 'area': if (v) put(f.x, (f.pre || '') + v); break;
        case 'lado': if (v) put(f.x, v); break;
        case 'ladoX': for (const o of f.opts) if (v === o[0]) put(o[2], 'X'); break;
        case 'one':
          if (!v) break;
          if (f.opts[0][2]) { for (const o of f.opts) if (v === o[0]) put(o[2], 'X'); }
          else { const o = f.opts.find(o => o[0] === v); put(f.x, (f.pre || '') + (f.write === 'key' ? v : (o ? o[1] : v))); }
          break;
        case 'many': for (const o of f.opts) if ((v || []).includes(o[0])) put(o[2], 'X'); break;
        case 'dscn': if (v) put(f.x, String(v)); break;
      }
    }
    if (type.numCol) put(type.numCol, idx + 1);
    return out;
  }

  /**
   * @param ExcelJS  librería
   * @param tplBuf   ArrayBuffer de la plantilla .xlsx
   * @param type     definición (TYPES)
   * @param head     {proyecto,ruta,tramo,de,a,responsable}
   * @param items    elementos ya ordenados
   * @param photosOf fn(item) → [{slot, w, h, base64}] (solo para tipos con fotos dentro del Excel)
   */
  async function fillTemplate(ExcelJS, tplBuf, type, head, items, photosOf) {
    const src = new ExcelJS.Workbook();
    await src.xlsx.load(tplBuf);
    const sws = src.worksheets.find(w => w.state !== 'hidden') || src.worksheets[0];
    const P = type.page;
    const pa = sws.pageSetup && sws.pageSetup.printArea ? parseRange(String(sws.pageSetup.printArea).split('!').pop()) : null;
    const lastCol = pa ? pa.c2 : Math.min(sws.columnCount, 30);
    const nPages = Math.max(1, Math.ceil(items.length / type.per));

    const wb = new ExcelJS.Workbook();
    wb.creator = 'App Monografías';
    const ps = Object.assign({}, sws.pageSetup);
    delete ps.printArea; delete ps.printTitlesRow; delete ps.printTitlesColumn;
    if (ps.fitToHeight === 0 && ps.fitToWidth) ps.fitToPage = true; // ExcelJS no lee fitToPage="true"
    const ws = wb.addWorksheet(sws.name || 'Monografía', { pageSetup: ps, properties: Object.assign({}, sws.properties), views: [{ showGridLines: false }] });
    for (let c = 1; c <= lastCol; c++) {
      const sc = sws.getColumn(c), oc = ws.getColumn(c);
      if (sc.width) oc.width = sc.width;
      if (sc.hidden) oc.hidden = true;
    }

    // merges e imágenes de la primera página
    const merges = (sws.model.merges || []).map(parseRange).filter(m => m && m.r1 >= 1 && m.r2 <= P && m.c1 <= lastCol);
    const imgs = [];
    // sin logo (pedido por Roberto: planillas más livianas). Para volver a ponerlo: type.logo = true
    if (type.logo) for (const im of sws.getImages()) {
      const tl = im.range.tl;
      if (tl.nativeRow >= P) continue;
      const media = src.getImage(Number(im.imageId));
      if (!media) continue;
      const id = wb.addImage({ buffer: media.buffer, extension: media.extension || 'png' });
      imgs.push({ id, range: im.range });
    }
    const rowH = [];
    for (let r = 1; r <= P; r++) rowH[r] = sws.getRow(r).height;

    for (let p = 0; p < nPages; p++) {
      const off = p * P;
      for (let r = 1; r <= P; r++) {
        const sr = sws.getRow(r), or = ws.getRow(r + off);
        if (rowH[r]) or.height = rowH[r];
        for (let c = 1; c <= lastCol; c++) {
          const sc = sr.getCell(c), oc = or.getCell(c);
          if (!sc.isMerged || sc.master === sc) { const v = plainValue(sc.value); if (v !== null && v !== undefined) oc.value = v; }
          if (sc.style) oc.style = JSON.parse(JSON.stringify(sc.style));
        }
      }
      for (const m of merges) ws.mergeCells(m.r1 + off, m.c1, m.r2 + off, m.c2);
      for (const im of imgs) {
        const tl = im.range.tl, br = im.range.br;
        const pos = { tl: { col: tl.nativeCol + (tl.nativeColOff || 0) / 9525 / 64, row: tl.nativeRow + off + (tl.nativeRowOff || 0) / 9525 / 20 } };
        if (br) pos.br = { col: br.nativeCol + (br.nativeColOff || 0) / 9525 / 64, row: br.nativeRow + off + (br.nativeRowOff || 0) / 9525 / 20 };
        else if (im.range.ext) pos.ext = im.range.ext;
        if (!pos.br && !pos.ext) continue;
        ws.addImage(im.id, pos);
      }
      // encabezado
      const H = type.hdr || {};
      const set = (addr, v) => { if (addr && v !== undefined && v !== null && v !== '') { const m = addr.match(/^([A-Z]+)(\d+)$/); ws.getCell(+m[2] + off, colNum(m[1])).value = v; } };
      set(H.proyecto, head.proyecto); set(H.ruta, head.ruta); set(H.tramo, head.tramo);
      set(H.de, head.de ? String(head.de) : ''); set(H.a, head.a ? String(head.a) : '');
      set(H.responsable, head.responsable);
      set(H.pagina, `${p + 1} de ${nPages}`);
      for (const addr of (type.clear || [])) { const m = addr.match(/^([A-Z]+)(\d+)$/); ws.getCell(+m[2] + off, colNum(m[1])).value = null; }
      if (p < nPages - 1) ws.getRow(off + P).addPageBreak();
    }

    // datos
    for (let i = 0; i < items.length; i++) {
      const p = Math.floor(i / type.per), s = i % type.per;
      const r0 = p * P + type.first + s * type.step;
      for (const [col, ro, val] of cellsForItem(type, items[i], i)) ws.getCell(r0 + ro, colNum(col)).value = val;
      // textos largos en celdas angostas: ajustar al alto de la fila
      for (const f of type.fields) {
        if (f.big && f.x) { const c = ws.getCell(r0, colNum(Array.isArray(f.x) ? f.x[0] : f.x)); if (c.value) c.font = Object.assign({}, c.font, { size: 16, bold: true }); }
        if (!f.fit || !f.x) continue;
        const c = ws.getCell(r0, colNum(Array.isArray(f.x) ? f.x[0] : f.x));
        if (typeof c.value !== 'string') continue;
        c.alignment = Object.assign({}, c.alignment, { wrapText: true, vertical: 'middle', horizontal: 'center' });
        if (c.value.length > 26) c.font = Object.assign({}, c.font, { size: 8 });
      }
      // fotos pegadas dentro de la planilla (OAT)
      if (photosOf && type.photos.some(ph => ph.area)) {
        const phs = await photosOf(items[i]);
        for (const ph of type.photos) {
          if (!ph.area) continue;
          const pic = phs.find(x => x.slot === ph.k);
          if (!pic) continue;
          const [c1, rA, c2, rB] = ph.area;
          const col1 = colNum(c1), col2 = colNum(c2);
          let wpx = 0, hpx = 0;
          for (let c = col1; c <= col2; c++) wpx += (ws.getColumn(c).width || 8.43) * 7 + 5;
          for (let r = r0 + rA; r <= r0 + rB; r++) hpx += (ws.getRow(r).height || 15) * 96 / 72;
          const pad = 6;
          const sc = Math.min((wpx - 2 * pad) / pic.w, (hpx - 2 * pad) / pic.h);
          const w = Math.max(10, Math.floor(pic.w * sc)), h = Math.max(10, Math.floor(pic.h * sc));
          // centrar: convertir desplazamiento en píxeles a fracción de columna/fila
          let dx = (wpx - w) / 2, cc = col1 - 1;
          while (cc < col2 - 1) { const cw = (ws.getColumn(cc + 1).width || 8.43) * 7 + 5; if (dx < cw) break; dx -= cw; cc++; }
          const colF = cc + dx / ((ws.getColumn(cc + 1).width || 8.43) * 7 + 5);
          let dy = (hpx - h) / 2, rr = r0 + rA - 1;
          while (rr < r0 + rB - 1) { const rh = (ws.getRow(rr + 1).height || 15) * 96 / 72; if (dy < rh) break; dy -= rh; rr++; }
          const rowF = rr + dy / ((ws.getRow(rr + 1).height || 15) * 96 / 72);
          const id = wb.addImage({ base64: pic.base64, extension: 'jpeg' });
          ws.addImage(id, { tl: { col: colF, row: rowF }, ext: { width: w, height: h }, editAs: 'oneCell' });
        }
      }
    }
    ws.pageSetup.printArea = `A1:${colLet(lastCol)}${nPages * P}`;
    return await wb.xlsx.writeBuffer();
  }

  g.MonoExport = { fillTemplate, cellsForItem, hhmmss };
})(typeof window !== 'undefined' ? window : globalThis);
