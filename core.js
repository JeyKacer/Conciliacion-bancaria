/* Conciliación bancaria BioLacta — lógica (sin interfaz).
   Funciona en navegador (window.Core) y en node (module.exports). */
(function (root) {
  'use strict';

  // ---------- utilidades ----------
  const DAY = 86400000;
  const pad = n => String(n).padStart(2, '0');
  function dayFromYMD(y, m, d) { return Math.round(Date.UTC(y, m - 1, d) / DAY); }
  function dayFromSerial(v) { return Math.round(v) - 25569; }           // serial de Excel -> días desde 1970
  function fmtDay(n) { if (n == null) return ''; const d = new Date(n * DAY); return pad(d.getUTCDate()) + '/' + pad(d.getUTCMonth() + 1) + '/' + d.getUTCFullYear(); }
  function monthKey(n) { const d = new Date(n * DAY); return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1); }
  function parseDateStr(s) {
    const m = /^\s*(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})\s*$/.exec(String(s || ''));
    if (!m) return null;
    let y = +m[3]; if (y < 100) y += 2000;
    if (+m[2] < 1 || +m[2] > 12 || +m[1] < 1 || +m[1] > 31) return null;
    return dayFromYMD(y, +m[2], +m[1]);
  }
  // "1.234,56" / "1234.56" / número -> centavos (entero)
  function toCents(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? Math.round(v * 100) : null;
    let s = String(v).replace(/[^\d,.\-]/g, '');
    if (!/\d/.test(s)) return null;
    const neg = s.indexOf('-') >= 0; s = s.replace(/-/g, '');
    const c = s.lastIndexOf(','), p = s.lastIndexOf('.');
    if (c >= 0 && p >= 0) { if (c > p) s = s.replace(/\./g, '').replace(',', '.'); else s = s.replace(/,/g, ''); }
    else if (c >= 0) s = s.replace(',', '.');
    else if (p >= 0 && (s.match(/\./g).length > 1 || /\.\d{3}$/.test(s))) s = s.replace(/\./g, '');
    const n = parseFloat(s); if (!isFinite(n)) return null;
    return Math.round(n * 100) * (neg ? -1 : 1);
  }
  function fmtMoney(c) {
    if (c == null) return '';
    const neg = c < 0; c = Math.abs(Math.round(c));
    const ent = Math.floor(c / 100).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
    return (neg ? '-' : '') + ent + ',' + pad(c % 100);
  }
  const clean = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
  const norm = s => clean(s).toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '');

  // ---------- hoja de cálculo -> grilla ----------
  // Cada celda: {v, w, d} donde d = día (si la celda es una fecha)
  function sheetGrid(XLSX, ws) {
    const out = [];
    if (!ws || !ws['!ref']) return out;
    const rg = XLSX.utils.decode_range(ws['!ref']);
    for (let r = rg.s.r; r <= rg.e.r; r++) {
      const row = [];
      for (let c = rg.s.c; c <= rg.e.c; c++) {
        const cell = ws[XLSX.utils.encode_cell({ r, c })];
        if (!cell || cell.v == null || cell.v === '') { row.push(null); continue; }
        const o = { v: cell.v, w: cell.w };
        if (cell.t === 'n') {
          let isDate = false;
          try { isDate = !!(cell.z && XLSX.SSF.is_date(cell.z)); } catch (e) { }
          if (!isDate && cell.w && /^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(String(cell.w).trim())) isDate = true;
          if (isDate && cell.v > 20000 && cell.v < 80000) o.d = dayFromSerial(cell.v);
        } else if (cell.t === 'd' && cell.v instanceof Date) {
          o.d = Math.round((cell.v.getTime() - cell.v.getTimezoneOffset() * 60000) / DAY);
        } else if (cell.t === 's') {
          const d = parseDateStr(cell.v); if (d != null) o.d = d;
        }
        row.push(o);
      }
      out.push(row);
    }
    return out;
  }
  const cv = c => (c ? c.v : null);
  const cs = c => (c ? clean(c.v) : '');

  // ---------- MAYOR de PSIG ----------
  // Devuelve {moneda, cuentas:[{rubro,codigo,nombre}], items:[...], saldosAnteriores:{rubro: centavos}}
  function parseMayor(XLSX, wb) {
    const items = [], saldos = {}, nombres = {};
    let moneda = null;
    for (const name of wb.SheetNames) {
      const g = sheetGrid(XLSX, wb.Sheets[name]);
      let rubroActual = '';
      for (const row of g) {
        const txt = row.map(cs);
        // encabezado: detecta moneda
        const hd = txt.find(t => /^D[ÉE]BITOS/i.test(t));
        if (hd) { moneda = /U\$S|USD|D[ÓO]L/i.test(hd) ? 'USD' : 'UYU'; continue; }
        if (row[0] && row[0].d == null && /^\d{4,}$/.test(txt[0])) { rubroActual = txt[0]; if (txt[1]) nombres[rubroActual] = txt[1]; }
        // saldo anterior
        const iSA = txt.findIndex(t => /saldo anterior/i.test(t));
        if (iSA >= 0) {
          let val = null;
          for (let j = 0; j < row.length; j++) { if (j !== iSA && row[j] && typeof row[j].v === 'number' && row[j].d == null && !(j === 0)) { if (val == null || val === 0) val = row[j].v; } }
          const fd = parseDateStr((txt[iSA].match(/(\d{1,2}\/\d{1,2}\/\d{2,4})/) || [])[1]);
          const rub = (row[0] && row[0].d == null && /^\d{4,}$/.test(txt[0])) ? txt[0] : (rubroActual || '');
          saldos[rub] = { cents: toCents(val || 0), fecha: fd };
          continue;
        }
        // fila de movimiento: primera celda con fecha en las primeras 4 columnas
        let d = -1;
        for (let j = 0; j < Math.min(4, row.length); j++) if (row[j] && row[j].d != null) { d = j; break; }
        if (d < 0) continue;
        const deb = toCents(typeof cv(row[d + 3]) === 'number' ? cv(row[d + 3]) : null) || 0;
        const cre = toCents(typeof cv(row[d + 4]) === 'number' ? cv(row[d + 4]) : null) || 0;
        if (!deb && !cre) continue;
        let codigo = '';
        for (let j = d + 5; j < row.length; j++) { const t = txt[j]; if (/^[A-Za-zÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑ .]{1,14}$/.test(t)) { codigo = t.toUpperCase(); break; } }
        const rubro = d >= 2 && /^\d{4,}$/.test(txt[d - 2]) ? txt[d - 2] : (d >= 2 ? rubroActual : '');
        items.push({
          fecha: row[d].d, monto: deb - cre,
          desc: txt[d + 2] || '(sin referencia)', ref: txt[d + 1] || '',
          rubro, codigo
        });
      }
    }
    const seen = {}, cuentas = [];
    for (const it of items) {
      const k = it.rubro + '|' + it.codigo;
      if (!seen[k]) { seen[k] = { rubro: it.rubro, codigo: it.codigo, nombre: nombres[it.rubro] || '', n: 0 }; cuentas.push(seen[k]); }
      seen[k].n++;
    }
    return { moneda, cuentas, items, saldosAnteriores: saldos };
  }

  // ---------- BROU (Excel de e-BROU) ----------
  function parseBROU(XLSX, wb) {
    let best = null, saldoIni = null, moneda = null, cuentaNro = '';
    for (const name of wb.SheetNames) {
      const g = sheetGrid(XLSX, wb.Sheets[name]);
      let h = -1, col = {};
      for (let i = 0; i < g.length; i++) {
        const t = g[i].map(x => norm(cv(x)));
        for (const s of t) {
          let m = /N. DE CUENTA\s+(.+)$/.exec(s); if (m && !/ANTERIOR/.test(s) && !cuentaNro) cuentaNro = m[1];
          m = /^MONEDA\s+(.+)$/.exec(s); if (m && !moneda) moneda = /U\$S|USD|DOL/.test(m[1]) ? 'USD' : 'UYU';
        }
        if (h < 0 && t.includes('FECHA') && t.includes('DEBITO') && t.includes('CREDITO')) {
          h = i;
          t.forEach((s, j) => { if (s === 'FECHA') col.f = j; else if (s === 'DESCRIPCION') col.d = j; else if (s.startsWith('NUMERO DE DOC')) col.n = j; else if (s === 'ASUNTO') col.a = j; else if (s === 'DEBITO') col.deb = j; else if (s === 'CREDITO') col.cre = j; else if (s === 'SALDO') col.s = j; });
        }
      }
      if (h < 0) continue;
      const items = [];
      for (let i = h + 1; i < g.length; i++) {
        const r = g[i];
        if (col.s != null && /SALDO INICIAL/.test(norm(cv(r[col.d]))) && saldoIni == null) saldoIni = toCents(cv(r[col.s]));
        if (!r[col.f] || r[col.f].d == null) continue;
        const deb = toCents(cv(r[col.deb])) || 0, cre = toCents(cv(r[col.cre])) || 0;
        if (!deb && !cre) continue;
        const asunto = col.a != null ? cs(r[col.a]) : '';
        items.push({ fecha: r[col.f].d, monto: cre - deb, desc: cs(r[col.d]) + (asunto ? ' · ' + asunto : ''), ref: col.n != null ? cs(r[col.n]) : '' });
      }
      // la primera hoja con movimientos es la original del banco
      if (!best && items.length) best = items;
    }
    if (!best) return null;
    return [{ banco: 'BROU', nombre: 'BROU ' + (cuentaNro || '') , moneda: moneda || 'UYU', items: best, saldoInicial: saldoIni, saldoFinal: null }];
  }

  // ---------- Itaú (Excel) ----------
  function parseItau(XLSX, wb) {
    const cuentas = [];
    for (const name of wb.SheetNames) {
      const g = sheetGrid(XLSX, wb.Sheets[name]);
      let h = -1, col = {}, meta = {};
      for (let i = 0; i < g.length; i++) {
        const t = g[i].map(x => norm(cv(x)));
        if (t.includes('TIPO DE CUENTA') && t.includes('NRO DE CUENTA') && g[i + 1]) {
          const n = g[i + 1].map(cs);
          meta = { tipo: n[t.indexOf('TIPO DE CUENTA')], mon: n[t.indexOf('MONEDA')], nro: n[t.indexOf('NRO DE CUENTA')] };
        }
        if (t.includes('FECHA') && t.includes('CONCEPTO') && t.includes('DEBITO')) {
          h = i; t.forEach((s, j) => { if (s === 'FECHA') col.f = j; else if (s === 'CONCEPTO') col.d = j; else if (s === 'DEBITO') col.deb = j; else if (s === 'CREDITO') col.cre = j; else if (s === 'SALDO') col.s = j; else if (s === 'REFERENCIA') col.r = j; else if (s === 'MONEDA') col.m = j; });
          break;
        }
      }
      if (h < 0) continue;
      const items = []; let ini = null, fin = null;
      for (let i = h + 1; i < g.length; i++) {
        const r = g[i]; const f = r[col.f]; if (!f) continue;
        const d = f.d != null ? f.d : parseDateStr(f.v); if (d == null) continue;
        const concepto = cs(r[col.d]);
        if (/SALDO\s+INICIAL/i.test(concepto)) { ini = toCents(cv(r[col.s])); continue; }
        if (/SALDO\s+FINAL/i.test(concepto)) { fin = toCents(cv(r[col.s])); continue; }
        const deb = toCents(cv(r[col.deb])) || 0, cre = toCents(cv(r[col.cre])) || 0;
        if (!deb && !cre) continue;
        const ref = col.r != null ? cs(r[col.r]) : '';
        items.push({ fecha: d, monto: cre - deb, desc: concepto + (ref ? ' · ' + ref : ''), ref: '' });
      }
      const mon = /D[ÓO]L|U\$S|USD/i.test(meta.mon || '') ? 'USD' : 'UYU';
      cuentas.push({ banco: 'ITAU', nombre: 'Itaú ' + (meta.tipo || '') + ' ' + (mon === 'USD' ? 'dólares' : 'pesos') + ' ' + (meta.nro || ''), moneda: mon, items, saldoInicial: ini, saldoFinal: fin });
    }
    return cuentas.length ? cuentas : null;
  }

  function parseBancoExcel(XLSX, wb) {
    return parseItau(XLSX, wb) || parseBROU(XLSX, wb);
  }

  // ---------- BBVA (PDF con texto) ----------
  // lines: array de strings (una por renglón del PDF, en orden de lectura)
  function parseBBVALines(lines) {
    const cuentas = []; let cur = null, prev = null, year = null;
    const AMT = '(-?[\\d.]+,\\d{2})';
    const reRow = new RegExp('^(\\d{1,2}/\\d{1,2}/\\d{2,4})\\s*(.*?)\\s*' + AMT + '(?:\\s+' + AMT + ')?$');
    let pendDesc = '';
    for (let raw of lines) {
      const line = clean(raw);
      if (!line) continue;
      const U = norm(line);
      const sec = /^(CUENTAS CORRIENTES|CAJA DE AHORROS?)\b.*?(PESOS URUGUAYOS|DOLARES U\.?S\.?A\.?|EUROS)\s*$/.exec(U);
      if (sec) {
        const mon = /PESOS/.test(sec[2]) ? 'UYU' : /DOLAR/.test(sec[2]) ? 'USD' : 'EUR';
        const tipo = /CAJA/.test(sec[1]) ? 'Caja de ahorros' : 'Cuenta corriente';
        const nombre = 'BBVA ' + tipo + ' ' + (mon === 'UYU' ? 'pesos' : mon === 'USD' ? 'dólares' : 'euros');
        // un estado de varias páginas repite el encabezado: seguir en la misma cuenta
        cur = cuentas.find(c => c.nombre === nombre);
        if (!cur) { cur = { banco: 'BBVA', nombre, moneda: mon, items: [], saldoInicial: null, saldoFinal: null, avisos: [] }; cuentas.push(cur); prev = null; }
        else prev = cur.saldoFinal;
        pendDesc = ''; continue;
      }
      if (!cur) continue;
      if (/^PROMEDIO MENSUAL/.test(U)) { cur = null; continue; }
      if (/^FECHA\s+DESCRIPCION/.test(U)) continue;
      const m = reRow.exec(line);
      if (!m) { if (!/\d{1,2}\/\d{1,2}\/\d{2}/.test(line)) pendDesc = line; continue; }
      const fecha = parseDateStr(m[1]);
      const a1 = toCents(m[3]), a2 = m[4] != null ? toCents(m[4]) : null;
      if (a2 == null) {            // sólo saldo: apertura o cierre
        if (cur.saldoInicial == null && !cur.items.length) { cur.saldoInicial = a1; cur.fechaInicial = fecha; }
        cur.saldoFinal = a1; prev = a1; pendDesc = ''; continue;
      }
      // importe + saldo: el signo sale de la variación del saldo
      let monto;
      if (prev != null && prev + a1 === a2) monto = a1;
      else if (prev != null && prev - a1 === a2) monto = -a1;
      else { monto = a2 - (prev || 0); cur.avisos.push('Renglón del ' + m[1] + ' (' + m[2] + '): el saldo no cierra con el importe leído, revisar.'); }
      let desc = clean(m[2]); if (!desc && pendDesc) desc = pendDesc;
      cur.items.push({ fecha, monto, desc: desc || '(sin descripción)', ref: '' });
      prev = a2; cur.saldoFinal = a2; pendDesc = '';
    }
    return cuentas;
  }

  // Extrae los renglones de texto de un PDF usando pdf.js
  async function pdfLines(pdfjsLib, data) {
    const pdf = await pdfjsLib.getDocument({ data, useSystemFonts: true }).promise;
    const out = [];
    for (let p = 1; p <= pdf.numPages; p++) {
      const page = await pdf.getPage(p);
      const tc = await page.getTextContent();
      const rows = [];
      for (const it of tc.items) {
        if (!it.str || !it.str.trim()) continue;
        const x = it.transform[4], y = it.transform[5];
        let row = rows.find(r => Math.abs(r.y - y) < 2.5);
        if (!row) { row = { y, parts: [] }; rows.push(row); }
        row.parts.push({ x, s: it.str });
      }
      rows.sort((a, b) => b.y - a.y);
      for (const r of rows) { r.parts.sort((a, b) => a.x - b.x); out.push(r.parts.map(q => q.s).join(' ')); }
    }
    return out;
  }

  // ---------- CONCILIACIÓN ----------
  // Busca un subconjunto de `cands` (misma señal) cuyos montos sumen exactamente `target`.
  function subsetSum(cands, target, maxItems, budget) {
    const abs = Math.abs(target);
    const arr = cands.filter(c => Math.abs(c.monto) <= abs).sort((a, b) => Math.abs(b.monto) - Math.abs(a.monto));
    const n = arr.length; if (!n) return null;
    const suf = new Array(n + 1).fill(0);
    for (let i = n - 1; i >= 0; i--) suf[i] = suf[i + 1] + Math.abs(arr[i].monto);
    if (suf[0] < abs) return null;
    if (suf[0] === abs) return arr.slice();
    const dead = new Set(); let steps = 0; const pick = [];
    function go(i, rem) {
      if (rem === 0) return true;
      if (i >= n || suf[i] < rem || pick.length >= maxItems) return false;
      if (++steps > budget) return false;
      const key = i * 1e11 + rem; if (dead.has(key)) return false;
      const v = Math.abs(arr[i].monto);
      if (v <= rem) { pick.push(arr[i]); if (go(i + 1, rem - v)) return true; pick.pop(); }
      // saltar repetidos del mismo importe para no explorar combinaciones equivalentes
      let j = i + 1; while (j < n && Math.abs(arr[j].monto) === v) j++;
      if (go(j, rem)) return true;
      if (pick.length === 0 || dead.size < 400000) dead.add(key);
      return false;
    }
    return go(0, abs) ? pick.slice() : null;
  }

  // banco, mayor: arrays de items {id, fecha, monto, ...}.  Devuelve grupos.
  function conciliar(banco, mayor, opt) {
    const dias = opt.dias, tol = opt.tol;
    const used = new Set(); const grupos = []; let gid = 1;
    const libre = x => !used.has(x.id);
    function add(tipo, bs, ms) {
      bs.forEach(x => used.add(x.id)); ms.forEach(x => used.add(x.id));
      const sb = bs.reduce((s, x) => s + x.monto, 0), sm = ms.reduce((s, x) => s + x.monto, 0);
      grupos.push({ id: 'g' + (gid++), tipo, b: bs.map(x => x.id), m: ms.map(x => x.id), dif: sm - sb });
    }
    const sign = x => (x.monto >= 0 ? 1 : -1);

    // 1) uno a uno, mismo importe, la fecha más cercana primero
    function unoAUno(tolC, tipo) {
      const pares = [];
      const byAmt = new Map();
      for (const b of banco) if (libre(b)) { if (tolC === 0) { if (!byAmt.has(b.monto)) byAmt.set(b.monto, []); byAmt.get(b.monto).push(b); } }
      for (const m of mayor) {
        if (!libre(m)) continue;
        const cand = tolC === 0 ? (byAmt.get(m.monto) || []) : banco.filter(b => libre(b) && sign(b) === sign(m) && Math.abs(b.monto - m.monto) <= tolC);
        for (const b of cand) { const dd = Math.abs(b.fecha - m.fecha); if (dd <= dias) pares.push([Math.abs(b.monto - m.monto), dd, b, m]); }
      }
      pares.sort((x, y) => x[0] - y[0] || x[1] - y[1] || x[3].fecha - y[3].fecha);
      for (const [, , b, m] of pares) if (libre(b) && libre(m)) add(tipo, [b], [m]);
    }
    unoAUno(0, 'exacto');

    // 2) varios contra uno (en ambos sentidos)
    // modo 'dia': todos los "varios" son del mismo día.  modo 'libre': cualquier combinación que pase el filtro.
    function grupo(unos, varios, unoEsMayor, filtro, tipo, modo, maxItems, soloSi) {
      const pend = unos.filter(libre).sort((a, b) => Math.abs(b.monto) - Math.abs(a.monto));
      for (const u of pend) {
        if (!libre(u) || (soloSi && !soloSi(u))) continue;
        const cands = varios.filter(v => libre(v) && sign(v) === sign(u) && filtro(u, v));
        if (cands.length < 2) continue;
        let sol = null;
        if (modo === 'dia') {
          const ds = [...new Set(cands.map(c => c.fecha))].sort((a, b) => Math.abs(a - u.fecha) - Math.abs(b - u.fecha));
          for (const d of ds) {
            const cd = cands.filter(c => c.fecha === d); if (cd.length < 2) continue;
            // con muchos movimientos el mismo día, una suma puede coincidir por casualidad: limitar el tamaño
            sol = subsetSum(cd, u.monto, cd.length <= 14 ? maxItems : 4, 30000); if (sol) break;
          }
        } else sol = subsetSum(cands, u.monto, maxItems, 80000);
        if (sol && sol.length >= 2) unoEsMayor ? add(tipo, sol, [u]) : add(tipo, [u], sol);
      }
    }
    const enVentana = (u, v) => Math.abs(u.fecha - v.fecha) <= dias;
    for (let vuelta = 0; vuelta < 3; vuelta++) {
      const antes = grupos.length;
      grupo(mayor, banco, true, enVentana, 'grupo', 'dia', 14);
      grupo(banco, mayor, false, enVentana, 'grupo', 'dia', 14);
      if (grupos.length === antes) break;
    }
    // 2b) varios contra varios: todo lo pendiente de un día en el mayor contra todo lo pendiente de un día en el banco
    for (const sg of [1, -1]) {
      const dm = [...new Set(mayor.filter(x => libre(x) && sign(x) === sg).map(x => x.fecha))].sort((a, b) => a - b);
      for (const d of dm) {
        const ms = mayor.filter(x => libre(x) && sign(x) === sg && x.fecha === d); if (!ms.length) continue;
        const tot = ms.reduce((s, x) => s + x.monto, 0);
        const db = [...new Set(banco.filter(x => libre(x) && sign(x) === sg && Math.abs(x.fecha - d) <= dias).map(x => x.fecha))].sort((a, b) => Math.abs(a - d) - Math.abs(b - d));
        for (const d2 of db) {
          const bs = banco.filter(x => libre(x) && sign(x) === sg && x.fecha === d2);
          if (bs.length + ms.length > 2 && bs.reduce((s, x) => s + x.monto, 0) === tot) { add('grupo', bs, ms); break; }
        }
      }
    }

    // 3) uno a uno con diferencia de centavos
    if (tol > 0) unoAUno(tol, 'aprox');

    // 4) gastos bancarios: un asiento del mayor contra todas las comisiones del mes
    const reGto = opt.reGastos || /G(AS)?TOS?\.?\s*(DE\s+)?(BANC|BCO)|COMISI/i;
    const mismoMes = (u, v) => monthKey(u.fecha) === monthKey(v.fecha);
    grupo(mayor, banco, true, mismoMes, 'gastos', 'libre', 200, u => reGto.test(u.desc));

    // 5) sugerencias: combinaciones de pocos movimientos en días distintos (quedan a confirmar)
    grupo(mayor, banco, true, enVentana, 'sugerido', 'libre', 4);
    grupo(banco, mayor, false, enVentana, 'sugerido', 'libre', 4);

    return grupos;
  }

  const Core = { fmtDay, fmtMoney, toCents, parseDateStr, monthKey, dayFromYMD, sheetGrid, parseMayor, parseBROU, parseItau, parseBancoExcel, parseBBVALines, pdfLines, subsetSum, conciliar, norm, clean };
  if (typeof module !== 'undefined' && module.exports) module.exports = Core; else root.Core = Core;
})(typeof window !== 'undefined' ? window : globalThis);
