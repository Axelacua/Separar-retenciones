const $ = id => document.getElementById(id);
const files = { pdf: [], xls: null };
let zipUrl = null;

function reset() {
  $('dl').hidden = true; $('wrap').hidden = true; $('aviso').hidden = true; $('tb').textContent = ''; $('status').textContent = '';
  if (zipUrl) { URL.revokeObjectURL(zipUrl); zipUrl = null; }
}
function setFile(key, drop, list) {
  let picked = [...list];
  if (key === 'pdf') picked = picked.filter(f => /\.pdf$/i.test(f.name));
  if (!picked.length) return;
  files[key] = key === 'pdf' ? picked : picked[0]; reset();
  $(drop).classList.add('full');
  $(drop).querySelector('span').textContent = key === 'pdf' && picked.length > 1
    ? `${picked.length} archivos: ${picked.map(f => f.name).join(', ')}` : picked[0].name;
  if (key === 'xls') loadExcel(picked[0]); else ready();
}
for (const [key, drop, input] of [['pdf','dPdf','fPdf'], ['xls','dXls','fXls']]) {
  $(input).onchange = e => setFile(key, drop, e.target.files);
  $(drop).ondragover = e => { e.preventDefault(); $(drop).classList.add('over'); };
  $(drop).ondragleave = () => $(drop).classList.remove('over');
  $(drop).ondrop = e => { e.preventDefault(); $(drop).classList.remove('over'); setFile(key, drop, e.dataTransfer.files); };
}
addEventListener('dragover', e => e.preventDefault());
addEventListener('drop', e => e.preventDefault());

const norm = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/[^A-Z0-9]/g, '');

// Campos que usa la página. "words" sirve para reconocer el título de la columna.
const FIELDS = [
  { key: 'FACTURA', label: 'Factura (obligatoria)', words: ['FACTURA', 'COMPROBANTE', 'FACT'] },
  { key: 'NOMBRE', label: 'Proveedor', words: ['NOMBRE', 'RAZONSOCIAL', 'PROVEEDOR', 'BENEFICIARIO'] },
  { key: 'CUIT', label: 'CUIT', words: ['CUIT', 'CUIL'] },
  { key: 'OBSERVACIONES', label: 'Nombre del archivo', words: ['OBSERVACION', 'UDP', 'ARCHIVO'] }
];
const isCuit = v => /^(20|23|24|27|30|33|34)[- ]?\d{8}[- ]?\d$/.test(v.trim());
const invoiceParts = v => isCuit(v) ? null
  : v.match(/(?<![\d-])(\d{1,5})\s*[-\u2010-\u2015]\s*(\d{1,8})(?![\d-])/) || v.match(/(?<!\d)(\d{4,5})(\d{8})(?!\d)/);
let book = null; // hojas del Excel cargado

function cellText(c) {
  if (!c || c.v == null || c.t === 'e') return '';
  if (c.t === 'n') return String(c.w && !/E\+/i.test(c.w) && !c.z?.toString().includes('d') ? c.w : c.v).trim();
  return String(c.w ?? c.v).trim();
}

function parseSheet(name, ws) {
  const rows = [];
  if (ws['!ref']) {
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let r = range.s.r; r <= Math.min(range.e.r, range.s.r + 20000); r++) {
      const cells = [];
      for (let c = range.s.c; c <= Math.min(range.e.c, range.s.c + 100); c++) cells[c] = cellText(ws[XLSX.utils.encode_cell({ r, c })]);
      if (cells.some(Boolean)) rows.push({ n: r + 1, cells });
    }
  }
  // Los títulos son la última fila "de texto" antes de la primera factura.
  const first = rows.findIndex(row => row.cells.some(v => v && invoiceParts(v)));
  const filled = row => row.cells.filter(Boolean).length;
  let head = -1;
  if (first < 0) { if (rows.length) head = 0; }
  else for (let i = first - 1; i >= 0 && head < 0; i--) if (filled(rows[i]) > 1) head = i;
  const data = rows.slice(head + 1);
  const width = Math.max(0, ...rows.map(row => row.cells.length));
  const columns = [];
  for (let c = 0; c < width; c++) {
    const title = head >= 0 ? rows[head].cells[c] || '' : '';
    if (title || data.some(row => row.cells[c])) columns.push({ c, title });
  }
  return { name, data, columns, invoices: data.filter(row => row.cells.some(v => v && invoiceParts(v))).length };
}

function guess(sheet) {
  const picked = {}, taken = new Set();
  const take = (key, col) => { if (col) { picked[key] = col.c; taken.add(col.c); } };
  const free = () => sheet.columns.filter(col => !taken.has(col.c));
  const best = score => free().map(col => ({ col, n: score(sheet.data.slice(0, 200).map(row => row.cells[col.c] || '')) }))
    .filter(x => x.n > 0).sort((a, b) => b.n - a.n)[0]?.col;
  const byTitle = f => f.words.reduce((hit, w) => hit || free().find(col => norm(col.title).includes(w)), null);
  const titled = col => FIELDS[0].words.some(w => norm(col.title).includes(w)) ? 0.5 : 0;
  take('FACTURA', sheet.columns.map(col => ({ col, n: sheet.data.filter(row => invoiceParts(row.cells[col.c] || '')).length }))
    .filter(x => x.n > 0).sort((a, b) => b.n + titled(b.col) - a.n - titled(a.col))[0]?.col);
  for (const f of FIELDS) if (picked[f.key] == null) take(f.key, byTitle(f));
  if (picked.CUIT == null) take('CUIT', best(v => v.filter(isCuit).length));
  if (picked.NOMBRE == null) take('NOMBRE', best(v => new Set(v.filter(x => /[A-Za-z]{3}/.test(x) && !invoiceParts(x))).size));
  return picked;
}

async function readExcel(buf) {
  let wb;
  try { wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellNF: true }); }
  catch { throw new Error('No pude abrir el archivo. Si tiene contraseña, quitásela y volvé a subirlo.'); }
  const sheets = wb.SheetNames.map(n => parseSheet(n, wb.Sheets[n])).filter(s => s.data.length);
  if (!sheets.length) throw new Error('El Excel está vacío.');
  return sheets;
}

const sheetNow = () => book[Number($('selSheet').value)];

function fillColumns() {
  const sheet = sheetNow(), picked = guess(sheet);
  for (const f of FIELDS) {
    const sel = $('col' + f.key);
    sel.textContent = '';
    sel.add(new Option(f.key === 'FACTURA' ? '— elegí una columna —' : f.key === 'OBSERVACIONES' ? 'Armarlo con proveedor + factura' : '— no tengo —', ''));
    for (const col of sheet.columns) {
      const sample = sheet.data.find(row => row.cells[col.c])?.cells[col.c] || '';
      sel.add(new Option(`${XLSX.utils.encode_col(col.c)}: ${col.title || '(sin título)'}${sample ? ` · ej. ${sample.slice(0, 30)}` : ''}`, col.c));
    }
    sel.value = picked[f.key] ?? '';
  }
  ready();
}

function ready() {
  $('go').disabled = !(files.pdf.length && book && $('colFACTURA').value !== '');
}

async function loadExcel(file) {
  book = null; $('mapping').hidden = true; ready();
  try {
    const sheets = await readExcel(await file.arrayBuffer());
    if (files.xls !== file) return;
    book = sheets;
    const sel = $('selSheet');
    sel.textContent = '';
    book.forEach((s, i) => sel.add(new Option(s.name, i)));
    const top = Math.max(...book.map(s => s.invoices));
    const base = book.findIndex(s => s.name.trim().toLowerCase() === 'base' && s.invoices === top);
    sel.value = base >= 0 ? base : book.findIndex(s => s.invoices === top);
    $('mapping').hidden = false;
    fillColumns();
  } catch (e) {
    console.error(e);
    $('status').textContent = 'Error: ' + e.message;
  }
}

// Filas de la hoja elegida, según las columnas seleccionadas.
function tableRows() {
  const col = Object.fromEntries(FIELDS.map(f => [f.key, $('col' + f.key).value]));
  const rows = sheetNow().data.map(row => {
    const out = { n: row.n };
    for (const f of FIELDS) out[f.key] = col[f.key] === '' ? '' : row.cells[col[f.key]] || '';
    return out;
  }).filter(row => col.FACTURA !== '' && (row.FACTURA || row.NOMBRE));
  if (col.OBSERVACIONES === '') rows.forEach(row => row.OBSERVACIONES = `${row.NOMBRE || 'RETENCION'} ${row.FACTURA}`);
  return { rows, sheet: sheetNow().name, hasCuit: col.CUIT !== '' };
}

async function readPages(bytes, label) {
  const doc = await pdfjsLib.getDocument({ data: bytes, isEvalSupported: false }).promise;
  const pages = [];
  for (let p = 1; p <= doc.numPages; p++) {
    $('status').textContent = `Leyendo ${label}: página ${p} de ${doc.numPages}…`;
    const content = await (await doc.getPage(p)).getTextContent();
    let text = '', prev = null;
    for (const it of content.items) {
      if (!it.str) { if (it.hasEOL) { text += '\n'; prev = null; } continue; }
      const x = it.transform[4], y = it.transform[5];
      if (prev) {
        if (Math.abs(y - prev.y) > 2) text += '\n';
        else if (Math.abs(x - prev.end) > 1) text += ' ';
      }
      text += it.str;
      prev = { y, end: x + it.width };
      if (it.hasEOL) { text += '\n'; prev = null; }
    }
    text = text.toUpperCase().replace(/[\u2010-\u2015\u2212]/g, '-').replace(/[ \t]*([-\/])[ \t]*/g, '$1');
    pages.push({
      text, name: norm(text),
      cuits: new Set((text.match(/(?<!\d)\d{2}[- ]?\d{8}[- ]?\d(?!\d)/g) || []).map(c => c.replace(/\D/g, '')))
    });
  }
  await doc.destroy();
  return pages;
}

// Cada certificado son 2 páginas (ORIGINAL + DUPLICADO).
function makeBlocks(pages) {
  const blocks = [];
  for (let i = 0; i < pages.length; ) {
    const next = pages[i + 1];
    const startsNew = next && /\bORIGINAL\b/.test(next.text) && !/\bDUPLICADO\b/.test(next.text);
    const idx = next && !startsNew ? [i, i + 1] : [i];
    blocks.push(idx);
    i += idx.length;
  }
  return blocks;
}

// Lee todos los PDF y numera sus páginas de corrido.
async function loadPdfs(list) {
  const pages = [], blocks = [], sources = [];
  for (const file of list) {
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const own = await readPages(bytes.slice(), file.name);
      if (!own.some(p => p.text.trim())) throw new Error('no tiene texto seleccionable (parece escaneado). Hace falta pasarle OCR antes.');
      const offset = pages.length;
      makeBlocks(own).forEach(b => blocks.push(b.map(i => i + offset)));
      own.forEach((p, i) => pages.push({ ...p, doc: sources.length, index: i }));
      sources.push({ name: file.name, pdf: await PDFLib.PDFDocument.load(bytes) });
    } catch (e) {
      const why = /encrypted/i.test(e.message) || e.name === 'PasswordException'
        ? 'está protegido. Guardalo sin protección (por ejemplo, "Imprimir como PDF") y volvé a subirlo.' : e.message;
      throw new Error(`${file.name}: ${why}`);
    }
  }
  return { pages, blocks, sources };
}

function describe(indices, pages, sources) {
  if (sources.length === 1) return 'páginas ' + indices.map(i => i + 1).join(', ');
  return sources.flatMap((s, d) => {
    const nums = indices.filter(i => pages[i].doc === d).map(i => pages[i].index + 1);
    return nums.length ? [`${s.name}: páginas ${nums.join(', ')}`] : [];
  }).join('; ');
}

// Mismo certificado (texto idéntico) presente en más de un PDF.
function repeated(picked, pages, blocks) {
  const seen = new Map();
  return blocks.filter(b => picked.includes(b[0])).some(b => {
    const text = b.map(i => pages[i].text).join('\f'), doc = pages[b[0]].doc;
    if (seen.has(text) && seen.get(text) !== doc) return true;
    seen.set(text, doc);
    return false;
  });
}

function match(row, pages, blocks, sources) {
  const m = invoiceParts(row.FACTURA);
  if (!m) return { error: `Factura vacía o con formato inválido: "${row.FACTURA}"` };
  const re = new RegExp(`(?<![\\d-])0*${Number(m[1])}-0*${Number(m[2])}(?:/\\d+)?(?![\\d-])`);
  const cuit = row.CUIT.replace(/\D/g, ''), name = norm(row.NOMBRE);
  const byInvoice = blocks.filter(b => b.some(i => re.test(pages[i].text)));
  if (!byInvoice.length) {
    const byCuit = cuit ? pages.flatMap((p, i) => p.cuits.has(cuit) ? [i] : []) : [];
    return { error: 'La factura no aparece en el PDF.' + (byCuit.length ? ` El CUIT sí figura en ${describe(byCuit, pages, sources)}: revisar el número de factura.` : ' El CUIT tampoco aparece.') };
  }
  const notes = [], picked = [];
  if (!cuit) {
    const named = byInvoice.filter(b => name.length > 2 && b.some(i => pages[i].name.includes(name)));
    if (named.length) return { picked: named.flat(), notes };
    const owners = new Set(byInvoice.map(b => [...new Set(b.flatMap(i => [...pages[i].cuits]))].sort().join()));
    if (owners.size === 1) return { picked: byInvoice.flat(), notes: ['Sin CUIT y el nombre no coincide: se tomó solo por factura, revisar.'] };
    return { error: `La factura figura en ${describe(byInvoice.flat(), pages, sources)}, de proveedores distintos, y sin CUIT no se puede saber cuál es.` };
  }
  for (const b of byInvoice) {
    const hasCuit = cuit.length === 11 && b.some(i => pages[i].cuits.has(cuit));
    const hasName = name.length > 2 && b.some(i => pages[i].name.includes(name));
    if (!hasCuit && !hasName) continue;
    if (!hasName && name) notes.push('Validado por CUIT (el nombre difiere).');
    else if (!hasCuit) notes.push('Coincide el nombre, pero NO el CUIT: revisar.');
    picked.push(...b);
  }
  if (!picked.length) return { error: `La factura figura en ${describe(byInvoice.flat(), pages, sources)}, pero no coinciden ni el CUIT ni el nombre.` };
  return { picked, notes: [...new Set(notes)] };
}

const fileName = s => s.toUpperCase().replace(/[\\\/:*?"<>|\x00-\x1f]+/g, '-').replace(/^[. ]+|[. ]+$/g, '').replace(/\.PDF$/, '');

function addRow(row, state, detail) {
  const tr = document.createElement('tr');
  [row.n, row.FACTURA, row.NOMBRE, state, detail].forEach((v, i) => {
    const td = document.createElement('td'); td.textContent = v; if (i === 3) td.className = state; tr.appendChild(td);
  });
  $('tb').appendChild(tr);
}

function showResult(ok, title, lines) {
  const box = $('aviso'), head = document.createElement('b'), list = document.createElement('ul');
  head.textContent = title;
  for (const line of lines) { const li = document.createElement('li'); li.textContent = line; list.appendChild(li); }
  box.textContent = ''; box.append(head, list);
  box.className = 'aviso ' + (ok ? 'bien' : 'mal'); box.hidden = false;
}

async function run() {
  reset();
  $('go').disabled = true;
  try {
    $('status').textContent = 'Leyendo el Excel…';
    const { rows, sheet, hasCuit } = tableRows();
    if (!rows.length) throw new Error(`La hoja "${sheet}" no tiene filas de datos.`);
    const { pages, blocks, sources } = await loadPdfs(files.pdf);
    const zip = new JSZip(), done = new Set(), log = [], used = new Set(), review = [], twice = [];
    let skipped = 0;
    $('wrap').hidden = false;
    for (const row of rows) {
      $('status').textContent = `Procesando fila ${row.n}…`;
      const name = fileName(row.OBSERVACIONES);
      let state, detail;
      if (!name) { state = 'ERROR'; detail = 'OBSERVACIONES está vacío: no hay nombre de archivo.'; }
      else if (done.has(name)) { state = 'SALTEADO'; detail = `${name}.pdf ya fue generado.`; skipped++; }
      else {
        const r = match(row, pages, blocks, sources);
        if (r.error) { state = 'ERROR'; detail = r.error; }
        else {
          const out = await PDFLib.PDFDocument.create();
          for (let d = 0; d < sources.length; d++) {
            const own = r.picked.filter(i => pages[i].doc === d).map(i => pages[i].index);
            if (own.length) (await out.copyPages(sources[d].pdf, own)).forEach(p => out.addPage(p));
          }
          if (repeated(r.picked, pages, blocks)) { r.notes.push('Atención: el mismo certificado está en más de un PDF y quedó repetido.'); twice.push(row.n); }
          zip.file(name + '.pdf', await out.save());
          done.add(name);
          r.picked.forEach(i => used.add(i));
          if (r.notes.some(n => n.includes('revisar'))) review.push(row.n);
          state = 'OK';
          detail = [`${name}.pdf (${describe(r.picked, pages, sources)})`, ...r.notes].join(' ');
        }
      }
      if (state === 'ERROR') log.push(`Fila ${row.n} | ${row.NOMBRE} | CUIT ${row.CUIT} | Factura ${row.FACTURA} | ${detail}`);
      addRow(row, state, detail);
    }
    if (log.length) zip.file('log_errores.txt', log.join('\r\n') + '\r\n');
    const summary = `${done.size} PDF generados, ${skipped} filas salteadas, ${log.length} con error.`;
    const unused = pages.flatMap((p, i) => used.has(i) ? [] : [i]);
    const ok = !log.length && !unused.length;
    const lines = [];
    if (log.length) lines.push(`${log.length} fila(s) del Excel sin match o con error: ${log.map(l => l.split(' | ')[0].replace('Fila ', '')).join(', ')}. Ver el detalle abajo.`);
    if (unused.length) lines.push(`${unused.length} página(s) del PDF no quedaron en ningún archivo: ${describe(unused, pages, sources)}.`);
    if (ok) lines.push('Todas las filas del Excel se encontraron y todas las páginas del PDF quedaron en algún archivo.');
    if (skipped) lines.push(`${skipped} fila(s) salteada(s) por nombre de archivo repetido.`);
    if (review.length) lines.push(`Revisar la(s) fila(s): ${review.join(', ')}.`);
    if (twice.length) lines.push(`Certificados repetidos entre PDF en la(s) fila(s): ${twice.join(', ')}.`);
    lines.push(`Hoja leída: "${sheet}"${hasCuit ? '' : ' (sin columna CUIT)'}.`);
    showResult(ok, ok ? '✅ Todas las retenciones matchearon' : '⚠️ No todas las retenciones matchearon', lines);
    if (done.size) {
      $('status').textContent = 'Armando el ZIP…';
      zipUrl = URL.createObjectURL(await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' }));
      $('dl').href = zipUrl; $('dl').download = 'certificados.zip'; $('dl').hidden = false;
      $('status').textContent = summary;
      $('dl').click();
    } else $('status').textContent = 'No se generó ningún PDF. ' + summary;
  } catch (e) {
    console.error(e);
    $('status').textContent = 'Error: ' + e.message;
  }
  $('go').disabled = false;
}
$('go').onclick = run;
$('selSheet').onchange = () => { reset(); fillColumns(); };
for (const f of FIELDS) $('col' + f.key).onchange = () => { reset(); ready(); };
