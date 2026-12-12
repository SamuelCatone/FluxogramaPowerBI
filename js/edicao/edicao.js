/* Fluxo do Power BI · edição do .pbit: excluir com cascata, editar DAX e M, desfazer e gerar o arquivo novo */
/* ===== EDIÇÃO ===== */
/* Tudo acontece numa cópia em memória do arquivo aberto (st.cur.zip e st.cur.data.schema).
   O arquivo original no computador nunca é alterado: o resultado sai como um .pbit novo. */

const ED_MAX_UNDO = 15;
// o .pbit do Power BI não tem entradas de pasta no zip; o JSZip criaria uma para cada arquivo gravado
const ED_ZIP_OPT = { createFolders: false };
const edExprStr = e => Array.isArray(e) ? e.join('\n') : (e || '');
// o Power BI grava expressões de várias linhas como lista de linhas
const edExprVal = s => /\n/.test(s) ? s.replace(/\r\n?/g, '\n').split('\n') : s;
const edEsc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const edJson = s => JSON.parse(String(s).replace(/^\uFEFF/, ''));
function edState() { return st.cur && st.cur.ed; }
function edPending() { const e = edState(); return !!(e && e.log.length); }
function edCanEdit() { return !!(st.cur && st.cur.zip && st.cur.data && st.cur.data.schema && !st.manual); }

/* ---------- referências dentro de DAX ---------- */
// a expressão cita a tabela (como 'Tabela'[x], Tabela[x], ou argumento: COUNTROWS(Tabela))
function daxUsesTable(expr, t) {
  const e = stripDax(expr); const q = "'" + t.replace(/'/g, "''") + "'";
  if (e.toLowerCase().includes(q.toLowerCase())) return true;
  if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(t)) return false;
  return new RegExp('(?<![\\w\'.\\[])' + edEsc(t) + '(?![\\w(])', 'i').test(e.replace(/\[[^\]]*\]/g, '[]'));
}
function daxUsesColumn(expr, t, c) {
  const e = stripDax(expr); const tq = "'" + t.replace(/'/g, "''") + "'";
  const tp = /^[A-Za-z_][A-Za-z0-9_]*$/.test(t) ? '(?:' + edEsc(tq) + '|(?<![\\w\'.])' + edEsc(t) + ')' : edEsc(tq);
  return new RegExp(tp + '\\s*\\[\\s*' + edEsc(c) + '\\s*\\]', 'i').test(e);
}

/* ---------- colunas ---------- */
// estrutura do código M: parênteses fechados e o "in" apontando para uma etapa que existe
function mOk(text) { const r = checkM(text); return !r.err.length && !r.warn.some(w => /"in"/.test(w)); }
function daxUsesBare(expr, c) { return new RegExp('(?<![\\w\'\\]])\\[\\s*' + edEsc(c) + '\\s*\\]', 'i').test(stripDax(expr)); }
// motivo para não excluir uma coluna (ou vazio quando pode)
function columnBlock(tb, col, allQ, model) {
  const p = (tb.partitions || [])[0] || {}; const typ = p.source && p.source.type;
  if (AUTO_RE.test(tb.name)) return 'tabela de data automática';
  if (col.type === 'calculatedTableColumn' || typ === 'calculated' && col.type !== 'calculated') return 'coluna de tabela calculada: mude a fórmula da tabela';
  if (col.type !== 'calculated' && typ !== 'm') return 'tabela que não vem do Power Query';
  // outra consulta lê esta tabela (acrescenta, mescla ou usa como fonte): tirar a coluna aqui
  // mudaria os dados de lá sem aviso, mesmo quando lá a coluna não é citada pelo nome
  const by = allQ.filter(q => q.name !== tb.name && mRefersTo(edExprStr(q.src.expression), tb.name)).map(q => q.name);
  if (col.type !== 'calculated' && by.length) return 'a consulta ' + by.join(', ') + ' lê esta tabela no Power Query';
  const rls = (model.roles || []).filter(r => (r.tablePermissions || []).some(tp => daxUsesColumn(edExprStr(tp.filterExpression), tb.name, col.name) || (tp.name === tb.name && daxUsesBare(edExprStr(tp.filterExpression), col.name))));
  if (rls.length) return 'usada na segurança (RLS) ' + rls.map(r => r.name).join(', ');
  return '';
}
// acrescenta uma etapa Table.RemoveColumns no fim da consulta
function mAppendRemove(m, cols) {
  const lst = '{' + cols.map(c => '"' + c.replace(/"/g, '""') + '"').join(', ') + '}';
  const sp = mSteps(m);
  if (!sp) return 'let\n    Fonte = ' + String(m).trim() + ',\n    #"Colunas sem uso removidas" = Table.RemoveColumns(Fonte, ' + lst + ', MissingField.Ignore)\nin\n    #"Colunas sem uso removidas"';
  const last = sp.last;
  let name = '#"Colunas sem uso removidas"', i = 2;
  while (sp.segs.some(x => x.trim().startsWith(name + ' ') || x.trim().startsWith(name + '='))) name = '#"Colunas sem uso removidas ' + (i++) + '"';
  const ind = ((sp.segs[sp.segs.length - 1] || '').match(/\n([ \t]*)\S/) || [0, '    '])[1];
  const body = sp.segs.join(','); const mb = mMask(body); let k = mb.length - 1; while (k >= 0 && /\s/.test(mb[k])) k--;
  const withComma = body.slice(0, k + 1) + ',' + body.slice(k + 1).replace(/\s*$/, '');
  return sp.head + withComma + '\n' + ind + name + ' = Table.RemoveColumns(' + last + ', ' + lst + ', MissingField.Ignore)\nin\n' + ind + name;
}

/* ---------- referências quebradas no relatório ---------- */
// o que o visual cita e não existe mais no modelo
function missingChecker() {
  const tables = st.cur.data.schema.model.tables || [];
  const T = new Map(tables.map(t => [t.name, new Set((t.columns || []).map(c => c.name))]));
  const M = new Set(); tables.forEach(t => (t.measures || []).forEach(m => M.add(m.name)));
  return refs => [...refs.measures].some(x => !M.has(x)) || [...refs.tables].some(x => !T.has(x)) || [...refs.columns].some(k => { const [t, c] = k.split('|'); return !T.has(t) || !T.get(t).has(c); });
}
function missingOf(refs) {
  const tables = st.cur.data.schema.model.tables || [];
  const T = new Map(tables.map(t => [t.name, new Set((t.columns || []).map(c => c.name))]));
  const M = new Set(); tables.forEach(t => (t.measures || []).forEach(m => M.add(m.name)));
  return [...[...refs.measures].filter(x => !M.has(x)).map(x => 'medida [' + x + ']'),
    ...[...refs.columns].filter(k => { const [t, c] = k.split('|'); return !T.has(t) || !T.get(t).has(c); }).map(k => k.replace('|', '[') + ']'),
    ...[...refs.tables].filter(x => !T.has(x) && ![...refs.columns].some(k => k.startsWith(x + '|'))).map(x => 'tabela ' + x)];
}
async function planFixReport(only) {
  const report = st.cur.data.report; const hit = missingChecker();
  const P = { fix: true, detail: new Map(), Cpqfix: new Map(), targets: [], Mfix: new Map(), Tfix: new Map(), vnew: new Map(), Q: new Set(), T: new Set(), M: new Set(), C: new Set(), R: [], V: new Set(), Vf: new Set(), Pg: new Set(), filters: 0, autoT: new Set(), warn: [], blocked: [], Cpq: new Map(), hit };
  const pbir = (report.pages || []).some(p => p.path);
  for (const pg of report.pages || []) {
    if (!only && hit(pg.pageRefs)) P.filters++;
    for (let i = 0; i < pg.visuals.length; i++) {
      const v = pg.visuals[i]; const key = pg.id + ':' + i;
      if (only && !only.includes(key)) continue;
      if (!hit(v.refs)) continue;
      P.detail.set(key, missingOf(v.refs));
      if (!pbir) { P.V.add(key); continue; }
      const j = edJson(await st.cur.zip.file(v.path).async('string')); const r = simVisual(j, P);
      if (r.left && !r.residual) { P.Vf.add(key); P.vnew.set(v.path, JSON.stringify(j, null, 2)); } else P.V.add(key);
    }
  }
  if (!only && hit(report.reportRefs)) P.filters++;
  return P;
}
/* Troca um campo do visual: Tabela[Coluna] antiga por outra que existe. */
function swapField(j, oT, oC, nT, nC) {
  const walk = (o, al) => {
    if (Array.isArray(o)) { o.forEach(x => walk(x, al)); return; }
    if (!o || typeof o !== 'object') return;
    if (Array.isArray(o.From)) { al = Object.assign({}, al); o.From.forEach(a => { if (a && a.Name) al[a.Name] = a.Entity; }); }
    const fix = (holder, key) => { const x = holder[key]; if (!x || x.Property !== oC || !x.Expression || !x.Expression.SourceRef) return; const sr = x.Expression.SourceRef;
      if (sr.Entity === oT) { sr.Entity = nT; x.Property = nC; } else if (sr.Source && al[sr.Source] === oT) { delete sr.Source; sr.Entity = nT; x.Property = nC; } };
    fix(o, 'Column'); fix(o, 'PropertyVariationSource');
    for (const k in o) walk(o[k], al);
  };
  walk(j, {});
  // nomes de consulta guardados como texto ("Tabela.Coluna")
  return JSON.parse(JSON.stringify(j).split(JSON.stringify(oT + '.' + oC).slice(1, -1)).join(JSON.stringify(nT + '.' + nC).slice(1, -1)));
}
async function applySwap(key, oT, oC, nT, nC) {
  const [pid, i] = [key.slice(0, key.lastIndexOf(':')), +key.slice(key.lastIndexOf(':') + 1)];
  const pg = st.cur.data.report.pages.find(p => p.id === pid); const v = pg && pg.visuals[i]; if (!v || !v.path) throw new Error('visual');
  const tx = edBegin('Campo trocado');
  const j = swapField(edJson(await tx.read(v.path)), oT, oC, nT, nC);
  await tx.write(v.path, JSON.stringify(j, null, 2));
  edCommit(tx, { kind: 'swap', label: 'Campo trocado em ' + pg.name + ' / ' + (v.title || visualTypeName(v.type)) + ': ' + oT + '[' + oC + '] → ' + nT + '[' + nC + ']' });
  await edRebuild();
}

/* ---------- parâmetro de campo: { ("Nome", NAMEOF('T'[x]), 0), ... } ---------- */
// lista de primeiro nível, pulando "texto" e 'nomes de tabela'
function daxScanList(text, open) {
  let depth = 0; const commas = [];
  for (let i = open; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"' || ch === "'") { const q = ch; i++; while (i < text.length) { if (text[i] === q) { if (text[i + 1] === q) { i += 2; continue; } break; } i++; } continue; }
    if (ch === '[') { const j = text.indexOf(']', i); if (j < 0) return null; i = j; continue; }
    if (ch === '(' || ch === '{') depth++;
    else if (ch === ')' || ch === '}') { depth--; if (depth === 0) return { end: i, commas }; }
    else if (ch === ',' && depth === 1) commas.push(i);
  }
  return null;
}
function daxDropParamRows(e, hit) {
  const text = String(e); const open = text.indexOf('{');
  if (open < 0 || text.slice(0, open).trim() || !/NAMEOF\s*\(/i.test(text)) return null;
  const sc = daxScanList(text, open); if (!sc || text.slice(sc.end + 1).trim()) return null;
  const cuts = [open, ...sc.commas, sc.end]; const rows = [];
  for (let i = 0; i < cuts.length - 1; i++) rows.push(text.slice(cuts[i] + 1, cuts[i + 1]));
  const keep = rows.filter(r => !hit(r));
  if (!keep.length || keep.length === rows.length) return null;
  const tail = (rows[rows.length - 1].match(/\s*$/) || [''])[0];
  const out = text.slice(0, open + 1) + keep.join(',').replace(/\s*$/, '') + tail + text.slice(sc.end);
  return hit(out) ? null : out;
}

/* ---------- referências dentro de M ---------- */
function mCode(text) { return String(text).replace(/(#?)"(?:[^"]|"")*"|\/\*[\s\S]*?\*\/|\/\/[^\n]*/g, (x, h) => h ? x : x[0] === '"' ? '""' : ' '); }
function mRefersTo(text, o) {
  const code = mCode(text);
  if (code.includes('#"' + o.replace(/"/g, '""') + '"')) return true;
  if (/[\s"]/.test(o)) return false;
  return new RegExp('(?<![\\w."#\\[])' + edEsc(o) + '(?![\\w"\\]])').test(code);
}
// percorre a partir do "{" e devolve o fim do bloco e as vírgulas de primeiro nível, pulando textos entre aspas
function mScanList(text, open) {
  let depth = 0; const commas = [];
  for (let i = open; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"') { i++; while (i < text.length) { if (text[i] === '"') { if (text[i + 1] === '"') { i += 2; continue; } break; } i++; } continue; }
    if (ch === '(' || ch === '[' || ch === '{') depth++;
    else if (ch === ')' || ch === ']' || ch === '}') { depth--; if (depth === 0) return { end: i, commas }; }
    else if (ch === ',' && depth === 1) commas.push(i);
  }
  return null;
}
/* Tira as consultas excluídas de dentro de Table.Combine({...}) (consultas acrescentadas).
   Devolve o código novo, ou null quando a consulta depende delas de outro jeito (mesclagem, fonte direta). */
function mDropRefs(m, gone) {
  let out = String(m); let changed = false; let from = 0;
  for (;;) {
    const re = /Table\.Combine\s*\(\s*\{/g; re.lastIndex = from; const r = re.exec(mMask(out)); if (!r) break;
    const open = r.index + r[0].length - 1; const sc = mScanList(mMask(out), open); if (!sc) return null;
    const cuts = [open, ...sc.commas, sc.end];
    const items = []; for (let i = 0; i < cuts.length - 1; i++) items.push(out.slice(cuts[i] + 1, cuts[i + 1]));
    const keep = items.filter(it => !gone.some(o => mRefersTo(it, o)));
    if (keep.length !== items.length) {
      if (!keep.length) return null;
      // mantém o espaço ou a quebra de linha que vinha antes do "}"
      const tail = (items[items.length - 1].match(/\s*$/) || [''])[0];
      const body = keep.join(',').replace(/\s*$/, '') + tail;
      out = out.slice(0, open + 1) + body + out.slice(sc.end); changed = true;
      from = open + 1 + body.length;
    } else from = sc.end;
  }
  if (gone.some(o => mRefersTo(out, o))) return null;
  return changed ? mCollapseCombine(String(m), out) : null;
}
/* Etapa que ficou "X = Table.Combine({Y})" depois do ajuste não faz nada: sai, e quem citava X passa a citar Y.
   Só mexe nas etapas que o ajuste encolheu; um Table.Combine de um item só que já existia fica como estava. */
const M_ID = '#"(?:[^"]|"")*"|[A-Za-zÀ-ÿ_][\\wÀ-ÿ.]*';
// apaga o conteúdo de textos e comentários mantendo as posições, para achar etapas, vírgulas e o "in" com segurança
function mMask(text) { return String(text).replace(/"(?:[^"]|"")*"|\/\*[\s\S]*?\*\/|\/\/[^\n]*/g, x => x[0] === '"' ? '"' + ' '.repeat(x.length - 2) + '"' : x.replace(/[^\n]/g, ' ')); }
function mSteps(text) {
  const mask = mMask(text);
  const lt = /^\s*let\b/.exec(mask); if (!lt) return null;
  const inR = /\bin\s*(#"\s*"|[A-Za-zÀ-ÿ_][\wÀ-ÿ.]*)\s*$/g; let r, inIdx = -1, last = '';
  while ((r = inR.exec(mask))) { inIdx = r.index; const k = r.index + r[0].indexOf(r[1]); last = text.slice(k, k + r[1].length); }
  if (inIdx < 0) return null;
  const start = lt.index + lt[0].length; const cuts = [start - 1]; let depth = 0;
  for (let i = start; i < inIdx; i++) { const ch = mask[i]; if ('([{'.includes(ch)) depth++; else if (')]}'.includes(ch)) depth--; else if (ch === ',' && depth === 0) cuts.push(i); }
  cuts.push(inIdx);
  const segs = []; for (let i = 0; i < cuts.length - 1; i++) segs.push(text.slice(cuts[i] + 1, i === cuts.length - 2 ? inIdx : cuts[i + 1]));
  return { head: text.slice(0, start), segs, tail: text.slice(inIdx), last };
}
function mSingleCombines(text) {
  const sp = mSteps(text); if (!sp) return new Map();
  const ID = '#"\\s*"|[A-Za-zÀ-ÿ_][\\wÀ-ÿ.]*';
  const re = new RegExp('^\\s*(' + ID + ')\\s*=\\s*Table\\.Combine\\s*\\(\\s*\\{\\s*(' + ID + ')\\s*\\}\\s*\\)\\s*$', 'd');
  const out = new Map(); sp.segs.forEach((s, i) => { const r = re.exec(mMask(s)); if (r) out.set(s.slice(...r.indices[1]), { i, to: s.slice(...r.indices[2]) }); });
  return out;
}
function mReplaceRef(text, from, to) {
  if (from.startsWith('#"')) return text.split(from).join(to);
  const mask = mMask(text); const re = new RegExp('(?<![\\wÀ-ÿ."#\\[])' + edEsc(from) + '(?![\\wÀ-ÿ"\\]])', 'g');
  let out = '', last = 0, r; while ((r = re.exec(mask))) { out += text.slice(last, r.index) + to; last = r.index + from.length; }
  return out + text.slice(last);
}
function mCollapseCombine(before, after) {
  const old = mSingleCombines(before); let text = after;
  for (;;) {
    const sp = mSteps(text); if (!sp) return text;
    const cand = [...mSingleCombines(text)].find(([name]) => !old.has(name));
    if (!cand) return text;
    const [name, { i, to }] = cand;
    const segs = sp.segs.filter((_, k) => k !== i);
    // a etapa que sai não pode citar a si mesma; o resto passa a citar a etapa anterior
    let body = segs.join(',');
    // a última etapa levava a quebra de linha antes do "in"
    if (i === sp.segs.length - 1) body = body.replace(/\s*$/, '') + (sp.segs[i].match(/\s*$/) || [''])[0];
    text = sp.head + mReplaceRef(body, name, to) + mReplaceRef(sp.tail, name, to);
    old.set(name, true);
  }
}
function allQueries() {
  const model = st.cur.data.schema.model; const out = [];
  (model.tables || []).forEach(t => { const p = (t.partitions || [])[0]; if (p && p.source && p.source.type === 'm') out.push({ name: t.name, src: p.source }); });
  (model.expressions || []).forEach(e => { if ((!e.kind || e.kind === 'm') && !out.some(x => x.name === e.name)) out.push({ name: e.name, src: e }); });
  return out;
}
/* Simula a retirada dos campos num visual (formato novo do relatório). Altera j e diz o que sobrou. */
function simVisual(j, P) {
  const keepFilter = f => !P.hit(collectRefs(f));
  const vis = j.visual || {}; const qs = vis.query && vis.query.queryState; let left = 0;
  if (qs) Object.keys(qs).forEach(role => {
    qs[role].projections = (qs[role].projections || []).filter(keepFilter);
    if (!qs[role].projections.length) delete qs[role]; else left += qs[role].projections.length;
  });
  if (vis.query && vis.query.sortDefinition && vis.query.sortDefinition.sort) { vis.query.sortDefinition.sort = vis.query.sortDefinition.sort.filter(keepFilter); if (!vis.query.sortDefinition.sort.length) delete vis.query.sortDefinition; }
  if (j.filterConfig && j.filterConfig.filters) j.filterConfig.filters = j.filterConfig.filters.filter(keepFilter);
  // formatação (rótulos, cores condicionais, títulos dinâmicos) que cita o item: sai só aquela propriedade
  [vis.objects, vis.visualContainerObjects].forEach(objs => { if (!objs) return; Object.keys(objs).forEach(k => {
    if (!Array.isArray(objs[k])) return;
    objs[k] = objs[k].filter(e => {
      if (!e || !e.properties) return true;
      const had = Object.keys(e.properties).length;
      Object.keys(e.properties).forEach(n => { if (P.hit(collectRefs(e.properties[n]))) delete e.properties[n]; });
      // a entrada ficou sem nenhuma propriedade ou é de um campo que saiu: não serve para mais nada
      return !(had && !Object.keys(e.properties).length) && !P.hit(collectRefs(e.selector || {}));
    });
    if (!objs[k].length) delete objs[k];
  }); });
  // sobrou algo que ainda cita o item excluído: o visual sai inteiro
  return { left, residual: P.hit(collectRefs(j)) };
}

/* ---------- plano de exclusão ---------- */
/* Recebe ids do grafo e devolve tudo que precisa sair junto para o arquivo abrir sem nada quebrado. */
async function planDelete(ids) {
  const model = st.cur.data.model; const g = st.g; const report = st.cur.data.report;
  const tables = model.tables || [];
  const byT = new Map(tables.map(t => [t.name, t]));
  const P = { targets: ids.slice(), Mfix: new Map(), Tfix: new Map(), vnew: new Map(), Q: new Set(), T: new Set(), M: new Set(), C: new Set(), R: [], V: new Set(), Vf: new Set(), Pg: new Set(), filters: 0, autoT: new Set(), warn: [] };
  const allQ = allQueries(); const qOf = new Set(allQ.map(q => q.name));
  // colunas: "c:Tabela|Coluna" (não são blocos do fluxo)
  P.blocked = []; P.Cpq = new Map();
  ids.filter(id => id.startsWith('c:')).forEach(id => {
    const k = id.slice(2); const [t, c] = k.split('|'); const tb = byT.get(t); const col = tb && (tb.columns || []).find(x => x.name === c);
    if (!col) return;
    const why = columnBlock(tb, col, allQ, model);
    if (why) P.blocked.push({ k, why }); else P.C.add(k);
  });
  ids.forEach(id => {
    const n = g.N.get(id); if (!n) return;
    if (n.type === 'origem') {
      if (id === 'o:gen:auto') return;
      if (id === 'o:gen:dax') n.data.queries.forEach(t => P.T.add(t));
      else n.data.queries.forEach(q => P.Q.add(q));
    } else if (n.type === 'consulta') P.Q.add(n.label);
    else if (n.type === 'tabela') P.T.add(n.label);
    else if (n.type === 'pasta') n.data.members.forEach(m => P.M.add(g.N.get(m).label));
    else if (n.type === 'medida') P.M.add(n.label);
    else if (n.type === 'visual') P.V.add(id.slice(2));
    else if (n.type === 'pagina') P.Pg.add(n.data.pg.id);
  });
  // propaga até não mudar mais nada
  const allMeasures = []; tables.forEach(t => (t.measures || []).forEach(m => allMeasures.push({ t: t.name, m })));
  // mesma regra de referência a medidas do fluxo, calculada uma vez por expressão
  const MR = measureRefMaps(tables); const mrCache = new Map();
  const usesM = e => { if (!mrCache.has(e)) mrCache.set(e, daxMeasureRefs(e, MR.byLower, MR.colsOf)); const s = mrCache.get(e); return [...P.M].some(x => s.has(x)); };
  const calcCols = []; tables.forEach(t => (t.columns || []).forEach(c => { if (c.type === 'calculated') calcCols.push({ t: t.name, c }); }));
  const calcTabs = tables.filter(t => ((t.partitions || [])[0] || {}).source && t.partitions[0].source.type === 'calculated' && !AUTO_RE.test(t.name));
  let size = -1;
  const total = () => P.Q.size + P.T.size + P.M.size + P.C.size;
  while (size !== total()) {
    size = total();
    P.Q.forEach(q => { if (byT.has(q)) P.T.add(q); });
    // consultas que leem as excluídas: acrescentar (Table.Combine) dá para ajustar; o resto sai junto
    const gone = [...P.Q];
    allQ.forEach(x => {
      if (P.Q.has(x.name)) { P.Mfix.delete(x.name); return; }
      const m = edExprStr(x.src.expression);
      if (!gone.some(o => mRefersTo(m, o))) { P.Mfix.delete(x.name); return; }
      const fixed = mDropRefs(m, gone);
      if (fixed) P.Mfix.set(x.name, { before: m, after: fixed }); else { P.Mfix.delete(x.name); P.Q.add(x.name); }
    });
    P.T.forEach(t => {
      const tb = byT.get(t); if (!tb) return;
      // a consulta de origem sai junto, senão volta a carregar a tabela
      if (qOf.has(t)) P.Q.add(t);
      (tb.measures || []).forEach(m => P.M.add(m.name));
      // datas automáticas penduradas nas colunas desta tabela
      (tb.columns || []).forEach(c => (c.variations || []).forEach(v => { if (v.defaultHierarchy && v.defaultHierarchy.table) { P.T.add(v.defaultHierarchy.table); P.autoT.add(v.defaultHierarchy.table); } }));
    });
    allMeasures.forEach(({ t, m }) => {
      if (P.M.has(m.name)) return;
      const e = edExprStr(m.expression);
      if ([...P.T].some(x => daxUsesTable(e, x)) || usesM(e) || [...P.C].some(k => { const [ct, cc] = k.split('|'); return daxUsesColumn(e, ct, cc) || (daxUsesTable(e, ct) && !MR.byLower.has(cc.toLowerCase()) && daxUsesBare(e, cc)); })) P.M.add(m.name);
    });
    calcCols.forEach(({ t, c }) => {
      const k = t + '|' + c.name; if (P.C.has(k) || P.T.has(t)) return;
      const e = edExprStr(c.expression);
      if ([...P.T].some(x => daxUsesTable(e, x)) || usesM(e) || [...P.C].some(k2 => { const [ct, cc] = k2.split('|'); return daxUsesColumn(e, ct, cc) || (ct === t && !MR.byLower.has(cc.toLowerCase()) && daxUsesBare(e, cc)); })) P.C.add(k);
    });
    calcTabs.forEach(t => {
      if (P.T.has(t.name)) return;
      const e = edExprStr(t.partitions[0].source.expression);
      const hitT = x => [...P.T].some(y => daxUsesTable(x, y)) || usesM(x) || [...P.C].some(k => { const [ct, cc] = k.split('|'); return daxUsesColumn(x, ct, cc); });
      if (!hitT(e)) { P.Tfix.delete(t.name); return; }
      // parâmetro de campo: sai só a linha do item excluído; se não sobrar nenhuma, sai a tabela
      const fixed = daxDropParamRows(e, hitT);
      if (fixed) P.Tfix.set(t.name, { before: e, after: fixed }); else { P.Tfix.delete(t.name); P.T.add(t.name); }
    });
    P.C.forEach(k => {
      const [t, c] = k.split('|'); const col = ((byT.get(t) || {}).columns || []).find(x => x.name === c);
      if (col) (col.variations || []).forEach(v => { if (v.defaultHierarchy && v.defaultHierarchy.table) { P.T.add(v.defaultHierarchy.table); P.autoT.add(v.defaultHierarchy.table); } });
    });
  }
  // colunas importadas saem também no Power Query; sem isso voltam na próxima atualização
  P.C.forEach(k => {
    const [t, c] = k.split('|'); if (P.T.has(t)) return;
    const tb = byT.get(t); const col = tb && (tb.columns || []).find(x => x.name === c); if (!col || col.type === 'calculated') return;
    const p = (tb.partitions || [])[0]; if (!p || !p.source || p.source.type !== 'm') return;
    (P.Cpq.get(t) || P.Cpq.set(t, []).get(t)).push(col.sourceColumn || col.name);
  });
  // confere o código novo de cada consulta antes de aceitar; se a estrutura não fechar, a coluna fica
  P.Cpqfix = new Map();
  P.Cpq.forEach((cols, t) => {
    // se a consulta também foi ajustada (Table.Combine), a etapa nova entra em cima do ajuste
    const q = allQ.find(x => x.name === t); const before = P.Mfix.has(t) ? P.Mfix.get(t).after : edExprStr(q.src.expression); const after = mAppendRemove(before, cols);
    if (mOk(after)) P.Cpqfix.set(t, { before, after });
    else { cols.forEach(c => { const col = (byT.get(t).columns || []).find(x => (x.sourceColumn || x.name) === c); if (col) { P.C.delete(t + '|' + col.name); P.blocked.push({ k: t + '|' + col.name, why: 'não consegui ajustar o código M desta consulta com segurança' }); } }); P.Cpq.delete(t); }
  });
  P.Mfix.forEach((fx, name) => { if (!mOk(fx.after)) { P.Mfix.delete(name); P.warn.push('Não consegui ajustar o código M de ' + name + ' com segurança. Edite essa consulta antes de excluir.'); P.Q.add(name); } });
  // consultas sem tabela (carga desabilitada) que só existem para a tabela excluída já entraram por 'ref'
  P.R = (model.relationships || []).filter(r => P.T.has(r.fromTable) || P.T.has(r.toTable) || P.C.has(r.fromTable + '|' + r.fromColumn) || P.C.has(r.toTable + '|' + r.toColumn));
  // relatório
  const hit = P.hit = refs => [...refs.measures].some(x => P.M.has(x)) || [...refs.tables].some(x => P.T.has(x)) || [...refs.columns].some(c => P.T.has(c.split('|')[0]) || P.C.has(c));
  const pbir = (report.pages || []).some(p => p.path); const cand = [];
  (report.pages || []).forEach(pg => {
    if (P.Pg.has(pg.id)) return;
    if (hit(pg.pageRefs)) P.filters++;
    pg.visuals.forEach((v, i) => {
      const key = pg.id + ':' + i;
      if (P.V.has(key) || !hit(v.refs)) return;
      if (pbir) cand.push({ key, v });
      else P.V.add(key);
    });
  });
  for (const { key, v } of cand) {
    const f = st.cur.zip.file(v.path); if (!f) { P.V.add(key); continue; }
    const j = edJson(await f.async('string')); const r = simVisual(j, P);
    if (r.left && !r.residual) { P.Vf.add(key); P.vnew.set(v.path, JSON.stringify(j, null, 2)); } else P.V.add(key);
  }
  if (hit(report.reportRefs)) P.filters++;
  (model.roles || []).forEach(r => (r.tablePermissions || []).forEach(tp => { if (!P.T.has(tp.name) && [...P.T].some(x => daxUsesTable(edExprStr(tp.filterExpression), x))) P.warn.push('A regra de segurança (RLS) "' + r.name + '" na tabela ' + tp.name + ' cita uma tabela excluída. Revise no Power BI Desktop.'); }));
  return P;
}
function planEmpty(P) { return !(P.Tfix.size || (P.fix && (P.V.size || P.Vf.size || P.filters)) || P.Mfix.size || P.Q.size || P.T.size || P.M.size || P.C.size || P.V.size || P.Vf.size || P.Pg.size); }

/* ---------- desfazer: cópia do modelo e dos arquivos do relatório tocados ---------- */
function edBegin(label) {
  const z = st.cur.zip; const files = new Map();
  const snap = { label, schema: JSON.stringify(st.cur.data.schema), files };
  const touch = async path => { if (files.has(path)) return; const f = z.file(path); files.set(path, f ? await f.async('uint8array') : null); };
  return {
    snap,
    async write(path, text) { await touch(path); z.file(path, text, ED_ZIP_OPT); },
    async remove(path) { await touch(path); z.remove(path); },
    async read(path) { const f = z.file(path); return f ? f.async('string') : null; }
  };
}
function edCommit(tx, entry) {
  const e = edState(); e.undo.push(tx.snap); if (e.undo.length > ED_MAX_UNDO) e.undo.shift();
  e.log.push(Object.assign({ em: new Date() }, entry));
}
async function edUndo() {
  const e = edState(); const s = e && e.undo.pop(); if (!s) return false;
  st.cur.data.schema = JSON.parse(s.schema);
  for (const [path, bytes] of s.files) { if (bytes === null) st.cur.zip.remove(path); else st.cur.zip.file(path, bytes, ED_ZIP_OPT); }
  e.log.pop();
  await edRebuild();
  return s.label;
}

/* ---------- aplicar a exclusão ---------- */
async function applyDelete(P, label) {
  const tx = edBegin(label);
  const model = st.cur.data.schema.model; const report = st.cur.data.report;
  // consultas que só perdem a parte acrescentada
  const allQ = allQueries();
  P.Mfix.forEach((fx, name) => { const q = allQ.find(x => x.name === name); if (q) q.src.expression = edExprVal(fx.after); });
  // colunas importadas: etapa Table.RemoveColumns no fim da consulta
  P.Cpqfix.forEach((fx, t) => { const q = allQueries().find(x => x.name === t); if (q) q.src.expression = edExprVal(fx.after); });
  // parâmetros de campo que só perdem uma linha
  P.Tfix.forEach((fx, name) => { const t = (model.tables || []).find(x => x.name === name); if (t) t.partitions[0].source.expression = edExprVal(fx.after); });
  // modelo
  model.tables = (model.tables || []).filter(t => !P.T.has(t.name));
  model.tables.forEach(t => {
    if (t.measures) t.measures = t.measures.filter(m => !P.M.has(m.name));
    if (t.columns) {
      t.columns = t.columns.filter(c => !P.C.has(t.name + '|' + c.name));
      t.columns.forEach(c => {
        if (c.sortByColumn && P.C.has(t.name + '|' + c.sortByColumn)) delete c.sortByColumn;
        if (c.variations) { c.variations = c.variations.filter(v => !(v.defaultHierarchy && P.T.has(v.defaultHierarchy.table)) && !P.R.some(r => r.name === v.relationship)); if (!c.variations.length) delete c.variations; }
      });
    }
    if (t.hierarchies) {
      t.hierarchies.forEach(h => { h.levels = (h.levels || []).filter(l => !P.C.has(t.name + '|' + l.column)); h.levels.forEach((l, i) => { l.ordinal = i; }); });
      t.hierarchies = t.hierarchies.filter(h => h.levels.length); if (!t.hierarchies.length) delete t.hierarchies;
    }
  });
  const relNames = new Set(P.R.map(r => r.name));
  model.relationships = (model.relationships || []).filter(r => !relNames.has(r.name) && !P.R.includes(r));
  if (model.expressions) { model.expressions = model.expressions.filter(e => !P.Q.has(e.name)); if (!model.expressions.length) delete model.expressions; }
  (model.roles || []).forEach(r => { if (r.tablePermissions) r.tablePermissions = r.tablePermissions.filter(tp => !P.T.has(tp.name)); });
  (model.annotations || []).forEach(a => {
    if (a.name === 'PBI_QueryOrder') { try { a.value = JSON.stringify(JSON.parse(a.value).filter(q => !P.Q.has(q) && !P.T.has(q))); } catch (e) {} }
  });
  // relatório
  const pages = report.pages || [];
  const pbir = pages.some(p => p.path);
  const vKey = (pg, i) => pg.id + ':' + i;
  const goneVisualNames = new Map(); // página -> nomes
  const noteGone = (pid, name) => { if (!name) return; (goneVisualNames.get(pid) || goneVisualNames.set(pid, new Set()).get(pid)).add(name); };
  const keepFilter = f => !P.hit(collectRefs(f));
  if (pbir) {
    const files = Object.keys(st.cur.zip.files);
    const rmDir = async dir => { for (const f of files.filter(p => p.startsWith(dir))) await tx.remove(f); };
    for (const pg of pages) {
      if (P.Pg.has(pg.id)) { await rmDir(pg.dir); continue; }
      for (let i = 0; i < pg.visuals.length; i++) {
        const v = pg.visuals[i]; const key = vKey(pg, i);
        if (P.V.has(key)) { await rmDir(v.path.replace(/visual\.json$/, '')); noteGone(pg.id, v.name); continue; }
        if (!P.Vf.has(key)) continue;
        await tx.write(v.path, P.vnew.get(v.path));
      }
      // filtros da página e interações com visuais que saíram
      const pj = edJson(await tx.read(pg.path)); let ch = false;
      if (pj.filterConfig && pj.filterConfig.filters) { const n0 = pj.filterConfig.filters.length; pj.filterConfig.filters = pj.filterConfig.filters.filter(keepFilter); ch = ch || n0 !== pj.filterConfig.filters.length; }
      const gone = goneVisualNames.get(pg.id);
      if (gone && pj.visualInteractions) { const n0 = pj.visualInteractions.length; pj.visualInteractions = pj.visualInteractions.filter(x => !gone.has(x.source) && !gone.has(x.target)); ch = ch || n0 !== pj.visualInteractions.length; }
      if (ch) await tx.write(pg.path, JSON.stringify(pj, null, 2));
    }
    // ordem das páginas
    if (P.Pg.size) {
      const pp = 'Report/definition/pages/pages.json'; const raw = await tx.read(pp);
      if (raw) { const j = edJson(raw); j.pageOrder = (j.pageOrder || []).filter(x => !P.Pg.has(x)); if (P.Pg.has(j.activePageName)) j.activePageName = j.pageOrder[0]; await tx.write(pp, JSON.stringify(j, null, 2)); }
    }
    // filtros do relatório
    const rp = 'Report/definition/report.json'; const rr = await tx.read(rp);
    if (rr) { const j = edJson(rr); if (j.filterConfig && j.filterConfig.filters) { const n0 = j.filterConfig.filters.length; j.filterConfig.filters = j.filterConfig.filters.filter(keepFilter); if (n0 !== j.filterConfig.filters.length) await tx.write(rp, JSON.stringify(j, null, 2)); } }
    // indicadores que apontam para visuais ou páginas que saíram
    for (const bp of files.filter(p => /^Report\/definition\/bookmarks\/[^/]+\.bookmark\.json$/.test(p))) {
      const raw = await tx.read(bp); if (!raw) continue; let j; try { j = edJson(raw); } catch (e) { continue; }
      const S = j.explorationState && j.explorationState.sections; if (!S) continue; let ch = false;
      Object.keys(S).forEach(pid => {
        if (P.Pg.has(pid)) { delete S[pid]; ch = true; return; }
        const gone = goneVisualNames.get(pid); const vc = S[pid].visualContainers;
        if (gone && vc) gone.forEach(n => { if (vc[n]) { delete vc[n]; ch = true; } });
      });
      if (P.Pg.has(j.explorationState.activeSection)) { j.explorationState.activeSection = Object.keys(S)[0] || ''; ch = true; }
      if (j.options && j.options.targetVisualNames) { const all = new Set([].concat(...[...goneVisualNames.values()].map(s => [...s]))); const n0 = j.options.targetVisualNames.length; j.options.targetVisualNames = j.options.targetVisualNames.filter(x => !all.has(x)); ch = ch || n0 !== j.options.targetVisualNames.length; }
      if (ch) await tx.write(bp, JSON.stringify(j, null, 2));
    }
  } else if (st.cur.zip.file('Report/Layout')) {
    // formato antigo: Layout em UTF-16 com JSON dentro de strings
    const bytes = await st.cur.zip.file('Report/Layout').async('uint8array');
    const lay = JSON.parse(decodeBytes(bytes));
    lay.sections = (lay.sections || []).filter((s, si) => {
      const pg = pages.find(p => p.loc && p.loc.s === si); if (pg && P.Pg.has(pg.id)) return false;
      const drop = new Set();
      if (pg) pg.visuals.forEach((v, i) => { if (P.V.has(vKey(pg, i)) || P.Vf.has(vKey(pg, i))) drop.add(v.loc.v); });
      s.visualContainers = (s.visualContainers || []).filter((vc, i) => !drop.has(i));
      if (typeof s.filters === 'string') { try { const f = JSON.parse(s.filters); if (Array.isArray(f)) s.filters = JSON.stringify(f.filter(x => keepFilter(deepParse(x)))); } catch (e) {} }
      return true;
    });
    P.Vf.forEach(k => P.V.add(k)); P.Vf.clear();
    if (typeof lay.filters === 'string') { try { const f = JSON.parse(lay.filters); if (Array.isArray(f)) lay.filters = JSON.stringify(f.filter(x => keepFilter(deepParse(x)))); } catch (e) {} }
    await tx.write('Report/Layout', edUtf16(JSON.stringify(lay)));
  }
  edCommit(tx, { kind: 'del', label, counts: { corrigidos: P.fix ? P.Vf.size : 0, parametros: P.Tfix.size, ajustadas: P.Mfix.size, consultas: P.Q.size, tabelas: [...P.T].filter(t => !AUTO_RE.test(t)).length, medidas: P.M.size, colunas: P.C.size, relacionamentos: P.R.filter(r => !AUTO_RE.test(r.toTable) && !AUTO_RE.test(r.fromTable)).length, visuais: P.V.size, ajustados: P.fix ? 0 : P.Vf.size, paginas: P.Pg.size } });
  await edRebuild();
}

/* ---------- editar fórmula (DAX) e código (M) ---------- */
function findMeasure(name) { for (const t of st.cur.data.schema.model.tables || []) { const m = (t.measures || []).find(x => x.name === name); if (m) return { t, m }; } return null; }
function findQuery(name) {
  const model = st.cur.data.schema.model;
  const t = (model.tables || []).find(x => x.name === name);
  if (t) { const p = (t.partitions || [])[0]; if (p && p.source && p.source.type === 'm') return { obj: p.source, kind: 'tabela' }; }
  const e = (model.expressions || []).find(x => x.name === name); if (e) return { obj: e, kind: 'expressao' };
  return null;
}
async function applyMeasure(name, expr) {
  const f = findMeasure(name); if (!f) throw new Error('Medida não encontrada');
  const before = edExprStr(f.m.expression);
  const tx = edBegin('Fórmula de ' + name);
  f.m.expression = edExprVal(expr);
  edCommit(tx, { kind: 'dax', label: 'Fórmula alterada: ' + name, before, after: expr });
  await edRebuild();
}
async function applyQuery(name, m) {
  const f = findQuery(name); if (!f) throw new Error('Consulta não encontrada');
  const before = edExprStr(f.obj.expression);
  const tx = edBegin('Código M de ' + name);
  f.obj.expression = edExprVal(m);
  edCommit(tx, { kind: 'm', label: 'Código M alterado: ' + name, before, after: m });
  await edRebuild();
}

/* ---------- conferências simples antes de salvar ---------- */
function balanceIssues(text, pairs) {
  const out = []; const stack = [];
  const open = Object.keys(pairs), close = Object.values(pairs);
  for (const ch of text) {
    if (open.includes(ch)) stack.push(ch);
    else if (close.includes(ch)) { const o = stack.pop(); if (!o || pairs[o] !== ch) { out.push('"' + ch + '" fechando sem abrir, ou fora de ordem.'); return out; } }
  }
  if (stack.length) out.push(stack.length + ' "' + stack[stack.length - 1] + '" aberto sem fechar.');
  return out;
}
function checkDax(expr) {
  const err = [], warn = [];
  if (!String(expr).trim()) { err.push('A fórmula está vazia.'); return { err, warn }; }
  if (((String(expr).replace(/""/g, '').match(/"/g) || []).length % 2)) err.push('Tem um texto entre aspas duplas que não foi fechado.');
  const e = stripDax(expr);
  // colchetes de coluna/medida primeiro, porque o nome pode ter parênteses
  const semNomes = e.replace(/\[[^\]]*\]/g, '[]').replace(/'(?:[^']|'')*'/g, "''");
  err.push(...balanceIssues(semNomes, { '(': ')', '{': '}' }));
  if ((e.match(/\[/g) || []).length !== (e.match(/\]/g) || []).length) err.push('Colchetes [ ] desbalanceados.');
  const model = st.cur.data.schema.model; const tables = model.tables || [];
  const tnames = new Set(tables.map(t => t.name.toLowerCase()));
  const mnames = new Set(); const cnames = new Set();
  tables.forEach(t => { (t.measures || []).forEach(m => mnames.add(m.name.toLowerCase())); (t.columns || []).forEach(c => cnames.add(c.name.toLowerCase())); });
  const vars = new Set(); let r; const vr = /\bVAR\s+([A-Za-z_][\w]*)/gi; while ((r = vr.exec(e))) vars.add(r[1].toLowerCase());
  const qt = /'((?:[^']|'')+)'/g; const badT = new Set();
  while ((r = qt.exec(e))) { const t = r[1].replace(/''/g, "'"); if (!tnames.has(t.toLowerCase())) badT.add(t); }
  if (badT.size) warn.push('Tabela não encontrada no modelo: ' + [...badT].join(', ') + '.');
  // [Nome] solto: medida (ou coluna no contexto de linha)
  const loose = /(?<![\w'\]])\[([^\]]+)\]/g; const badM = new Set();
  while ((r = loose.exec(e))) { const n = r[1].trim().toLowerCase(); if (!mnames.has(n) && !cnames.has(n) && !vars.has(n)) badM.add(r[1].trim()); }
  if (badM.size) warn.push('Não achei medida ou coluna com estes nomes: ' + [...badM].map(x => '[' + x + ']').join(', ') + '. Pode ser uma coluna criada na própria fórmula; se não for, o Power BI vai acusar erro.');
  return { err, warn };
}
function checkM(m) {
  const err = [], warn = [];
  const s = String(m || '');
  if (!s.trim()) { err.push('O código está vazio.'); return { err, warn }; }
  const semStr = s.replace(/#?"(?:[^"]|"")*"/g, '""').replace(/\/\*[\s\S]*?\*\/|\/\/[^\n]*/g, ' ');
  if (((s.replace(/""/g, '').match(/"/g) || []).length % 2)) err.push('Tem um texto entre aspas que não foi fechado.');
  err.push(...balanceIssues(semStr, { '(': ')', '[': ']', '{': '}' }));
  if (/\blet\b/.test(semStr) !== /\bin\b/.test(semStr)) warn.push('Um "let" precisa de um "in" no final, com o nome da última etapa.');
  // etapa citada no "in" precisa existir
  const inM = /\bin\s+(#"(?:[^"]|"")*"|[A-Za-zÀ-ÿ_][\wÀ-ÿ.]*)\s*$/.exec(s.trim());
  if (inM) { const last = inM[1].replace(/^#"|"$/g, ''); const steps = parseSteps(s).map(x => x.name); if (steps.length && !steps.includes(last)) warn.push('O "in" aponta para "' + last + '", que não é nenhuma etapa da consulta.'); }
  return { err, warn };
}

/* ---------- reconstruir o fluxo depois de uma edição ---------- */
async function edRebuild() {
  const p = st.cur; const schema = p.data.schema;
  const report = await parseReport(p.zip);
  p.data = { model: schema.model || {}, report, schema };
  p.g = buildGraph(p.data); p.g.colUse = columnUsage(p.data, p.g);
  save();
  const view = Object.assign({}, st.view), exp = new Set(st.exp), pexp = new Set(st.pexp), auto = st.showAuto;
  st.cmp = null;
  openParsed(p);
  st.view = view; st.exp = exp; st.pexp = pexp; st.showAuto = auto;
  render(); applyView();
  if (typeof edUi === 'function') edUi();
}

/* ---------- gerar o .pbit editado ---------- */
function edUtf16(s) { const b = new Uint8Array(s.length * 2); for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); b[2 * i] = c & 255; b[2 * i + 1] = c >> 8; } return b; }
async function edBuildFile() {
  const p = st.cur; const z = p.zip;
  // o Power BI grava o modelo em UTF-16, com quebra de linha do Windows
  z.file('DataModelSchema', edUtf16(JSON.stringify(p.data.schema, null, 2).replace(/\n/g, '\r\n')), ED_ZIP_OPT);
  // SecurityBindings guarda vínculos criptografados do arquivo original; alterado o conteúdo, o Desktop recusa o arquivo se ele continuar
  if (z.file('SecurityBindings')) {
    z.remove('SecurityBindings');
    const ct = z.file('[Content_Types].xml');
    if (ct) { const txt = new TextDecoder('utf-8', { ignoreBOM: true }).decode(await ct.async('uint8array')); z.file('[Content_Types].xml', new TextEncoder().encode(txt.replace(/<Override\s+PartName="\/SecurityBindings"[^>]*\/>/, ''))); }
  }
  return z.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 }, mimeType: 'application/octet-stream' });
}
function edFileName() { return (st.file || 'modelo').replace(/\.pbit$/i, '').replace(/_editado$/, '') + '_editado.pbit'; }
