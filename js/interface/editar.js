/* Fluxo do Power BI · telas da edição: botões no painel, editor de fórmula e código, exclusão e lista de alterações */
/* ---------- botões no painel de detalhes ---------- */
const ED_DEL_TYPES = ['origem', 'consulta', 'tabela', 'pasta', 'medida', 'visual', 'pagina'];
function editActions(n) {
  if (!edCanEdit() || !n || n.manual) return '';
  if (n.auto || n.id === 'o:gen:auto' || !ED_DEL_TYPES.includes(n.type)) return '';
  const b = [];
  if (n.type === 'medida') b.push('<button class="btn" data-ed="dax">Editar fórmula</button>');
  if (n.type === 'consulta' && findQuery(n.label)) b.push('<button class="btn" data-ed="m">Editar código M</button>');
  b.push(`<button class="btn danger" data-ed="del">Excluir${n.type === 'pasta' ? ' a pasta inteira' : ''}…</button>`);
  if (n.type === 'tabela') { const k = unusedColIds(n.label).length; if (k) b.push(`<button class="btn danger" data-ed="delunusedcols">Excluir ${k} ${k > 1 ? 'colunas' : 'coluna'} sem uso…</button>`); }
  const extra = [];
  if (n.type === 'visual' && brokenCols(n).length + (n.data.missM || []).length + (n.data.missT || []).length) {
    b.unshift('<button class="btn" data-ed="fixvis">Corrigir referências quebradas…</button>');
    brokenCols(n).forEach(k => {
      const [t, c] = k.split('|'); const cand = swapCandidates(c);
      extra.push(`<div class="swaprow"><span>Trocar <code>${esc(t)}[${esc(c)}]</code> por</span>${cand.length ? `<select data-swapfrom="${esc(k)}">${cand.map(x => `<option value="${esc(x)}">${esc(x.replace('|', '[') + ']')}</option>`).join('')}</select><button class="btn" data-ed="swap">Trocar</button>` : '<em>nenhuma coluna com esse nome no modelo</em>'}</div>`);
    });
  }
  if (n.type === 'pagina' && n.data.visuals && n.data.visuals.some(v => { const x = st.g.N.get(v); return x && x.badges.some(bd => bd.t === 'campo quebrado'); })) b.unshift('<button class="btn" data-ed="fixpage">Corrigir referências quebradas da página…</button>');
  return `<div class="edbox"><div class="btnrow">${b.join('')}</div>${extra.join('')}</div>`;
}

// colunas sem uso que dá para tirar (vêm do Power Query, ou são calculadas)
function unusedColIds(onlyTable) {
  const out = []; const CU = st.g.colUse || {}; const tables = st.cur.data.schema.model.tables || [];
  // tabela lida por outra consulta no Power Query não é resto, mesmo sem coluna usada no modelo
  const allQ = allQueries(); const readByPq = name => allQ.some(q => q.name !== name && mRefersTo(edExprStr(q.src.expression), name));
  tables.forEach(t => {
    if (AUTO_RE.test(t.name) || (onlyTable && t.name !== onlyTable) || !CU[t.name]) return;
    const p = (t.partitions || [])[0] || {}; const fromPq = p.source && p.source.type === 'm';
    const un = (t.columns || []).filter(c => { const u = CU[t.name][c.name]; return u && !u.uses.size && (fromPq || c.type === 'calculated'); });
    // nenhuma coluna usada e nenhuma medida guardada: a tabela inteira é resto, sai como tabela
    if (!onlyTable && un.length && un.length === (t.columns || []).filter(c => !/^RowNumber/.test(c.name)).length && !(t.measures || []).length && !readByPq(t.name) && !st.cur.data.schema.model.relationships.some(r => (r.fromTable === t.name || r.toTable === t.name) && !AUTO_RE.test(r.toTable))) { out.push('t:' + t.name); return; }
    un.forEach(c => out.push('c:' + t.name + '|' + c.name));
  });
  return out;
}
function colActions(t, c) {
  if (!edCanEdit()) return '';
  return `<div class="edbox"><div class="btnrow"><button class="btn danger" data-ed="delcol" data-t="${esc(t)}" data-c="${esc(c)}">Excluir coluna…</button></div></div>`;
}
// campos do visual que apontam para tabela ou coluna que não existe
function brokenCols(n) {
  const tables = st.cur.data.schema.model.tables || [];
  return [...((n.data.v && n.data.v.refs.columns) || [])].filter(k => { const [t, c] = k.split('|'); const tb = tables.find(x => x.name === t); return !tb || !(tb.columns || []).some(x => x.name === c); });
}
function swapCandidates(c) {
  const out = []; (st.cur.data.schema.model.tables || []).forEach(t => { if (AUTO_RE.test(t.name)) return; (t.columns || []).forEach(x => { if (x.name.toLowerCase() === c.toLowerCase()) out.push(t.name + '|' + x.name); }); });
  return out;
}
function diagActions(x) {
  if (!edCanEdit()) return '';
  if (x.key === 'unusedT') return '<button class="btn danger" data-eddiag="tables">Excluir todas as tabelas sem uso…</button>';
  if (x.key === 'unusedM') return '<button class="btn danger" data-eddiag="measures">Excluir todas as medidas sem uso…</button>';
  if (x.key === 'unusedC') return '<button class="btn danger" data-eddiag="cols">Excluir todas as colunas sem uso…</button>';
  if (/^(broken|miss):/.test(x.key)) return '<button class="btn" data-eddiag="fix">Corrigir todas as referências quebradas…</button>';
  return '';
}

/* ---------- editor de DAX e M ---------- */
let edCheckT = 0;
function showEditor(id) {
  const n = st.g.N.get(id); if (!n) return;
  const isM = n.type === 'consulta';
  const cur = isM ? edExprStr(findQuery(n.label).obj.expression) : edExprStr(findMeasure(n.label).m.expression);
  const out = [`<button class="back" data-go="${esc(id)}">← ${esc(n.label)}</button>`];
  out.push(`<div class="ph t-${n.type}"><span class="kind">${isM ? 'Editar código M' : 'Editar fórmula DAX'}</span><h2>${esc(n.label)}</h2></div>`);
  if (isM) out.push('<p class="meta">Mudanças no código M só valem quando você atualizar os dados no Power BI Desktop. Se a consulta passar a devolver colunas diferentes, as medidas e visuais que usam essas colunas podem quebrar.</p>');
  else { const reach = pagesAndVisuals(id); out.push(`<p class="meta">${reach.visuals.length ? 'A mudança aparece em ' + reach.visuals.length + (reach.visuals.length > 1 ? ' visuais' : ' visual') + ', incluindo os que usam medidas que dependem desta.' : 'Nenhum visual usa esta medida hoje.'}</p>`); }
  out.push(`<textarea class="edcode" id="edCode" spellcheck="false" data-kind="${isM ? 'm' : 'dax'}" data-id="${esc(id)}">${esc(cur.replace(/^\n+|\n+$/g, ''))}</textarea>`);
  out.push('<div id="edChk" class="edchk"></div>');
  out.push('<div class="btnrow"><button class="primary" data-ed="save">Salvar alteração</button><button class="btn" data-ed="cancel">Cancelar</button></div>');
  out.push('<p class="note-s">Eu confiro o básico aqui (parênteses, aspas e nomes que não existem). Erros de sintaxe mais finos só aparecem ao abrir o arquivo no Power BI Desktop.</p>');
  $('#pbody').innerHTML = backLinks() + out.join('');
  $('#panel').hidden = false; document.body.classList.add('panel-open'); st.panelMode = 'edit';
  const ta = $('#edCode'); ta.focus(); ta.setSelectionRange(0, 0); ta.scrollTop = 0;
  runEdCheck();
}
function runEdCheck(force) {
  const ta = $('#edCode'); if (!ta) return null;
  const r = ta.dataset.kind === 'm' ? checkM(ta.value) : checkDax(ta.value);
  const box = $('#edChk');
  box.innerHTML = r.err.length || r.warn.length
    ? (r.err.length ? `<div class="alert"><strong>Precisa corrigir</strong><ul>${r.err.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>` : '') +
      (r.warn.length ? `<div class="alert soft"><strong>Vale conferir</strong><ul>${r.warn.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>` : '')
    : '<p class="edok">Nenhum problema encontrado na conferência básica.</p>';
  if (force) box.scrollIntoView({ block: 'nearest' });
  return r;
}
async function saveEditor(btn) {
  const ta = $('#edCode'); const n = st.g.N.get(ta.dataset.id); if (!n) return;
  const r = runEdCheck(true);
  if (r.err.length && btn.dataset.armed !== '1') { btn.dataset.armed = '1'; btn.textContent = 'Salvar mesmo assim'; return; }
  const before = ta.dataset.kind === 'm' ? edExprStr(findQuery(n.label).obj.expression) : edExprStr(findMeasure(n.label).m.expression);
  const val = ta.value.replace(/\r\n?/g, '\n');
  if (val.trim() === before.trim()) { toast('Nada mudou.'); showPanel(n.id); return; }
  // mantém as linhas em branco do começo e do fim que o Power BI costuma gravar nas medidas
  const next = ta.dataset.kind === 'dax' && /^\n/.test(before) ? '\n' + val.replace(/^\n+|\n+$/g, '') + '\n' : val;
  btn.disabled = true;
  try {
    if (ta.dataset.kind === 'm') await applyQuery(n.label, next); else await applyMeasure(n.label, next);
    toast('Alteração salva na cópia de trabalho. Baixe o .pbit editado quando terminar.');
    if (st.g.N.has(n.id)) select(n.id, { reveal: true }); else showEdits();
  } catch (e) { console.warn(e); toast('Não consegui aplicar a alteração.'); btn.disabled = false; }
}

/* ---------- exclusão com prévia do que sai junto ---------- */
let edPlan = null;
async function showDelete(ids) { renderPlan(await planDelete(ids), ids); }
async function showFix(only) { renderPlan(await planFixReport(only), []); }
function renderPlan(P, ids) {
  const N = st.g.N;
  edPlan = { P, ids };
  const cols = ids.filter(id => id.startsWith('c:'));
  const one = N.get(ids[0]);
  const nT = ids.filter(id => id.startsWith('t:')).length;
  const title = P.fix ? 'Referências quebradas' : cols.length && cols.length + nT === ids.length && nT ? cols.length + ' colunas e ' + nT + (nT > 1 ? ' tabelas' : ' tabela') + ' sem uso' : cols.length === ids.length ? (cols.length === 1 ? cols[0].slice(2).replace('|', '[') + ']' : cols.length + ' colunas') : ids.length === 1 ? one.label : ids.length + ' blocos';
  const kind = P.fix ? 'Corrigir' : 'Excluir ' + (cols.length === ids.length ? (cols.length === 1 ? 'coluna' : '') : ids.length === 1 ? TYPE_NAMES[one.type].toLowerCase() : '');
  const out = [!P.fix && ids.length === 1 && one ? `<button class="back" data-go="${esc(ids[0])}">← ${esc(one.label)}</button>` : ''];
  out.push(`<div class="ph t-${ids.length === 1 && one ? one.type : 'tabela'}"><span class="kind">${esc(kind)}</span><h2>${esc(title)}</h2></div>`);
  if (P.blocked && P.blocked.length) out.push(`<div class="alert soft"><strong>${P.blocked.length} ${P.blocked.length > 1 ? 'colunas ficam' : 'coluna fica'}, porque tirar quebraria outra parte:</strong><ul>${P.blocked.slice(0, 30).map(x => `<li><code>${esc(x.k.replace('|', '[') + ']')}</code>: ${esc(x.why)}</li>`).join('')}</ul>${P.blocked.length > 30 ? '<p class="note-s">e mais ' + (P.blocked.length - 30) + '</p>' : ''}</div>`);
  if (planEmpty(P)) { out.push(`<p class="meta">${P.fix ? 'Nenhuma referência quebrada para corrigir.' : 'Não há nada para excluir aqui.'}</p>`); $('#pbody').innerHTML = backLinks() + out.join(''); $('#panel').hidden = false; document.body.classList.add('panel-open'); st.panelMode = 'edit'; return; }
  if (P.fix) out.push('<p class="meta">Estes visuais citam tabelas, colunas ou medidas que não existem mais no modelo. Sai só o que está quebrado: campos, filtros e formatação que apontam para o que não existe. Se a ideia é manter o campo, use o botão Trocar no painel do visual.</p>');
  const chipsOr = (arr, mk) => `<div class="chips">${arr.map(x => N.has(mk(x)) ? chip(mk(x)) : `<span class="chip">${esc(x)}</span>`).join('')}</div>`;
  const sec = (t, n, body) => n ? `<h3>${t} (${n})</h3>${body}` : '';
  const userT = [...P.T].filter(t => !AUTO_RE.test(t));
  const chosenN = ids.filter(id => N.get(id) && ['medida', 'pasta'].includes(N.get(id).type)).length;
  const depCount = chosenN ? [...P.M].filter(m => !ids.some(id => { const n = N.get(id); return n && (n.label === m && n.type === 'medida' || n.type === 'pasta' && n.data.members.includes('m:' + m)); })).length : 0;
  if (depCount) out.push(`<div class="alert"><strong>${depCount} ${depCount > 1 ? 'outras medidas usam' : 'outra medida usa'} o que você vai excluir e ${depCount > 1 ? 'sairiam' : 'sairia'} junto.</strong> Confira a lista abaixo antes de confirmar.</div>`);
  if (cols.length && (P.M.size || P.V.size)) out.push(`<div class="alert"><strong>Atenção: ${[P.M.size ? P.M.size + (P.M.size > 1 ? ' medidas usam' : ' medida usa') : '', P.V.size ? P.V.size + (P.V.size > 1 ? ' visuais mostram' : ' visual mostra') : ''].filter(Boolean).join(' e ')} estas colunas e ${P.M.size + P.V.size > 1 ? 'sairiam' : 'sairia'} junto.</strong> Confira a lista antes de confirmar.</div>`);
  if (!P.fix) out.push('<div class="alert soft">Tudo o que está listado abaixo sai do arquivo editado, para ele abrir sem nada quebrado. Confira antes de confirmar. Dá para desfazer depois.</div>');
  out.push(sec('Consultas do Power Query', P.Q.size, chipsOr([...P.Q], q => 'q:' + q)));
  out.push(sec('Consultas ajustadas, que continuam', P.Mfix.size, `<ul class="cl2">${[...P.Mfix].map(([q, fx]) => `<li>${N.has('q:' + q) ? chip('q:' + q) : esc(q)}<details><summary>Ver antes e depois</summary><p class="cl">Antes</p><pre class="code">${esc(fx.before.trim())}</pre><p class="cl">Depois</p><pre class="code">${esc(fx.after.trim())}</pre></details></li>`).join('')}</ul><p class="note-s">Estas consultas acrescentavam (Table.Combine) os dados do que vai sair. Eu tiro só essa parte e elas seguem com o resto. As tabelas, medidas e visuais delas continuam.</p>`));
  out.push(sec('Tabelas', userT.length, chipsOr(userT, t => 't:' + t)));
  out.push(sec('Parâmetros de campo ajustados, que continuam', P.Tfix.size, `<ul class="cl2">${[...P.Tfix].map(([t, fx]) => `<li>${N.has('t:' + t) ? chip('t:' + t) : esc(t)}<details><summary>Ver antes e depois</summary><p class="cl">Antes</p><pre class="code">${esc(fx.before.trim())}</pre><p class="cl">Depois</p><pre class="code">${esc(fx.after.trim())}</pre></details></li>`).join('')}</ul><p class="note-s">Sai só a linha do item excluído. O parâmetro e os visuais que usam ele continuam com as outras opções.</p>`));
  // medidas escolhidas x medidas que caem junto porque usam o que sai
  const chosen = new Set(); ids.forEach(id => { const n = N.get(id); if (!n) return; if (n.type === 'medida') chosen.add(n.label); if (n.type === 'pasta') n.data.members.forEach(m => chosen.add(N.get(m).label)); });
  const depM = [...P.M].filter(m => !chosen.has(m));
  if (chosen.size) {
    out.push(sec(chosen.size > 1 ? 'Medidas escolhidas' : 'Medida escolhida', chosen.size, chipsOr([...chosen], m => 'm:' + m)));
    out.push(sec('Medidas que usam esta e saem junto', depM.length, chipsOr(depM, m => 'm:' + m) + '<p class="note-s">Elas citam a medida excluída na fórmula. Se ficassem, dariam erro. Para manter alguma delas, cancele, edite a fórmula dela para não usar esta e exclua de novo.</p>'));
  } else out.push(sec('Medidas', P.M.size, chipsOr([...P.M], m => 'm:' + m)));
  const byTab = {}; [...P.C].forEach(k => { const [t, c] = k.split('|'); (byTab[t] = byTab[t] || []).push(c); });
  out.push(sec('Colunas', P.C.size, `<ul class="cl2">${Object.keys(byTab).map(t => `<li>${N.has('t:' + t) ? chip('t:' + t) : esc(t)}<span class="ft">${esc(byTab[t].join(', '))}</span></li>`).join('')}</ul>` + (P.Cpq.size ? `<p class="note-s">Saem também no Power Query: uma etapa "Colunas sem uso removidas" (Table.RemoveColumns) entra no fim de ${P.Cpq.size} ${P.Cpq.size > 1 ? 'consultas' : 'consulta'}. Assim elas não voltam na próxima atualização, e o arquivo fica mais leve.</p>` : '')));
  out.push(sec('Relacionamentos', P.R.filter(r => !AUTO_RE.test(r.toTable)).length, `<ul class="cl2">${P.R.filter(r => !AUTO_RE.test(r.toTable)).map(r => `<li><code>${esc(r.fromTable)}[${esc(r.fromColumn)}] → ${esc(r.toTable)}[${esc(r.toColumn)}]</code></li>`).join('')}</ul>`));
  const vIds = k => 'v:' + k;
  out.push(sec('Visuais excluídos', P.V.size, chipsOr([...P.V], vIds) + `<p class="note-s">${P.fix ? 'Estes visuais só mostram o que está quebrado, então ficariam vazios e saem inteiros.' : 'Estes visuais só mostram o que vai sair, então saem inteiros.'}</p>`));
  if (P.fix) {
    const li = k => `<li>${N.has('v:' + k) ? chip('v:' + k) : esc(k)}<span class="ft">Aponta para o que não existe: ${esc((P.detail.get(k) || []).join(', '))}</span></li>`;
    out.push(sec('Visuais corrigidos', P.Vf.size, `<ul class="cl2">${[...P.Vf].map(li).join('')}</ul><p class="note-s">Sai só o que cita o que não existe: o campo, o filtro, ou a formatação (por exemplo, cor fixa para um valor de uma coluna que mudou de nome). O resto do visual fica como está.</p>`));
  } else
  out.push(sec('Visuais que só perdem o campo', P.Vf.size, chipsOr([...P.Vf], vIds) + '<p class="note-s">Estes continuam no relatório com os outros campos que já tinham. Se sobrar algo que ainda cite o item excluído, como formatação condicional, o visual sai inteiro.</p>'));
  out.push(sec('Páginas', P.Pg.size, chipsOr([...P.Pg], p => 'p:' + p)));
  if (P.filters) out.push(`<p class="meta">Filtros de página ou de relatório que ${P.fix ? 'apontam para o que não existe' : 'usam o que sai'} também serão removidos.</p>`);
  const autoN = [...P.T].filter(t => AUTO_RE.test(t)).length;
  if (autoN) out.push(`<p class="note-s">Também saem ${autoN} ${autoN > 1 ? 'tabelas ocultas' : 'tabela oculta'} de data automática ligadas às colunas excluídas.</p>`);
  P.warn.forEach(w => out.push(`<div class="alert soft">${esc(w)}</div>`));
  out.push(`<div class="btnrow"><button class="primary${P.fix ? '' : ' danger'}" data-ed="confirm">${P.fix ? 'Corrigir' : depCount ? 'Excluir junto com as ' + depCount + ' que dependem' : 'Excluir tudo isso'}</button><button class="btn" data-ed="cancel">Cancelar</button></div>`);
  $('#pbody').innerHTML = backLinks() + out.join('');
  $('#panel').hidden = false; document.body.classList.add('panel-open'); st.panelMode = 'edit';
  $('#pbody').scrollTop = 0;
}
async function confirmDelete(btn) {
  if (!edPlan) return;
  const { P, ids } = edPlan; const N = st.g.N;
  const cols = ids.filter(id => id.startsWith('c:'));
  const label = P.fix ? 'Corrigidas referências quebradas' : 'Excluído: ' + (cols.length === ids.length ? (cols.length === 1 ? 'coluna ' + cols[0].slice(2).replace('|', '[') + ']' : cols.length + ' colunas') : ids.length === 1 ? TYPE_NAMES[N.get(ids[0]).type].toLowerCase() + ' ' + N.get(ids[0]).label : ids.length + ' blocos');
  btn.disabled = true; btn.textContent = 'Excluindo…';
  try { await applyDelete(P, label); edPlan = null; select(null); showEdits(); toast((P.fix ? 'Corrigido' : 'Excluído') + ' na cópia de trabalho. Baixe o .pbit editado quando terminar.'); }
  catch (e) { console.warn('Exclusão falhou:', e); toast('Não consegui aplicar. Nada foi alterado.'); btn.disabled = false; btn.textContent = P.fix ? 'Corrigir' : 'Excluir tudo isso'; }
}

/* ---------- lista de alterações, desfazer e baixar ---------- */
const ED_COUNT_NAMES = { corrigidos: ['visual corrigido', 'visuais corrigidos'], parametros: ['parâmetro ajustado', 'parâmetros ajustados'], ajustadas: ['consulta ajustada', 'consultas ajustadas'], consultas: ['consulta', 'consultas'], tabelas: ['tabela', 'tabelas'], medidas: ['medida', 'medidas'], colunas: ['coluna', 'colunas'], relacionamentos: ['relacionamento', 'relacionamentos'], visuais: ['visual excluído', 'visuais excluídos'], ajustados: ['visual ajustado', 'visuais ajustados'], paginas: ['página', 'páginas'] };
function showEdits() {
  const e = edState(); if (!e) return;
  const out = [backLinks()];
  out.push(`<div class="ph"><span class="kind">Edição</span><h2>${e.log.length ? e.log.length + (e.log.length > 1 ? ' alterações' : ' alteração') : 'Nenhuma alteração'}</h2></div>`);
  out.push(`<p class="meta">As alterações ficam numa cópia de trabalho neste navegador. O arquivo ${esc(st.file)} no seu computador não muda. Ao baixar, sai um arquivo novo: <strong>${esc(edFileName())}</strong>.</p>`);
  if (e.log.length) {
    out.push(`<ol class="edlog">${e.log.map(x => {
      const c = x.counts ? Object.keys(x.counts).filter(k => x.counts[k]).map(k => x.counts[k] + ' ' + ED_COUNT_NAMES[k][x.counts[k] > 1 ? 1 : 0]).join(', ') : '';
      const code = x.before != null ? `<details><summary>Ver antes e depois</summary><p class="cl">Antes</p><pre class="code">${esc(x.before.trim())}</pre><p class="cl">Depois</p><pre class="code">${esc(x.after.trim())}</pre></details>` : '';
      return `<li><strong>${esc(x.label)}</strong>${c ? `<span class="ft">${esc(c)}</span>` : ''}${code}</li>`;
    }).join('')}</ol>`);
    out.push(`<div class="btnrow"><button class="primary" data-ed="download">Baixar .pbit editado</button><button class="btn" data-ed="undo"${e.undo.length ? '' : ' disabled'}>Desfazer a última</button></div>`);
    out.push('<h3>Depois de baixar</h3><ol class="steps edsteps"><li>Abra o arquivo novo no Power BI Desktop.</li><li>Informe as credenciais das fontes, se ele pedir. O arquivo editado não leva as credenciais salvas do original.</li><li>Atualize os dados e confira as páginas que tinham os itens alterados.</li><li>Se estiver tudo certo, salve como .pbix normalmente.</li></ol>');
  } else out.push('<p class="meta">Selecione um bloco no fluxo e use os botões Editar ou Excluir no painel.</p>');
  $('#pbody').innerHTML = out.join('');
  $('#panel').hidden = false; document.body.classList.add('panel-open'); st.panelMode = 'edits';
  $('#pbody').scrollTop = 0;
}
async function edDownload(btn) {
  if (btn) { btn.disabled = true; btn.textContent = 'Gerando o arquivo…'; }
  try { const blob = await edBuildFile(); await offerFile(edFileName(), blob); }
  catch (e) { console.warn('Gerar .pbit falhou:', e); toast('Não consegui gerar o arquivo.'); }
  if (btn) { btn.disabled = false; btn.textContent = 'Baixar .pbit editado'; }
}
function edUi() {
  const e = edState(); const n = e ? e.log.length : 0;
  const b = $('#btnEd'); if (!b) return;
  b.hidden = !n; $('#edCount').textContent = n || '';
}

function setupEdit() {
  $('#btnEd').addEventListener('click', () => { if (st.panelMode === 'edits' && panelOpen()) hidePanel(); else showEdits(); });
  $('#pbody').addEventListener('click', async e => {
    const b = e.target.closest('[data-ed]'); if (!b) return;
    const a = b.dataset.ed;
    if (a === 'dax' || a === 'm') showEditor(st.sel);
    else if (a === 'del') { const ids = [...(st.selSet.size > 1 ? st.selSet : [st.sel])].filter(id => { const n = st.g.N.get(id); return n && !n.auto && id !== 'o:gen:auto' && ED_DEL_TYPES.includes(n.type); }); if (ids.length) showDelete(ids); }
    else if (a === 'cancel') { if (st.sel && st.g.N.has(st.sel)) showPanel(st.sel); else hidePanel(); }
    else if (a === 'save') saveEditor(b);
    else if (a === 'confirm') confirmDelete(b);
    else if (a === 'download') edDownload(b);
    else if (a === 'delcol') showDelete(['c:' + b.dataset.t + '|' + b.dataset.c]);
    else if (a === 'delunusedcols') { const ids = unusedColIds(st.g.N.get(st.sel).label); if (ids.length) showDelete(ids); }
    else if (a === 'fixvis') showFix([st.sel.slice(2)]);
    else if (a === 'fixpage') showFix(st.g.N.get(st.sel).data.visuals.map(v => v.slice(2)));
    else if (a === 'swap') {
      const sel = b.parentElement.querySelector('select'); const [oT, oC] = sel.dataset.swapfrom.split('|'); const [nT, nC] = sel.value.split('|'); const id = st.sel;
      b.disabled = true;
      try { await applySwap(id.slice(2), oT, oC, nT, nC); toast('Campo trocado: ' + oT + '[' + oC + '] → ' + nT + '[' + nC + ']'); if (st.g.N.has(id)) select(id, { reveal: true }); else showEdits(); }
      catch (e) { console.warn(e); toast('Não consegui trocar o campo.'); b.disabled = false; }
    }
    else if (a === 'undo') { b.disabled = true; const l = await edUndo(); if (l) toast('Desfeito: ' + l); showEdits(); }
  });
  $('#pbody').addEventListener('click', e => {
    const b = e.target.closest('[data-eddiag]'); if (!b) return;
    const a = b.dataset.eddiag; const N = [...st.g.N.values()];
    if (a === 'tables') showDelete((st.diag.find(x => x.key === 'unusedT') || { ids: [] }).ids.slice());
    else if (a === 'measures') showDelete(N.filter(n => n.type === 'medida' && n.data.unused).map(n => n.id));
    else if (a === 'cols') showDelete(unusedColIds());
    else if (a === 'fix') showFix();
  });
  $('#pbody').addEventListener('input', e => { if (e.target.id === 'edCode') { clearTimeout(edCheckT); edCheckT = setTimeout(runEdCheck, 350); const s = $('[data-ed="save"]'); if (s && s.dataset.armed) { s.dataset.armed = ''; s.textContent = 'Salvar alteração'; } } });
  $('#pbody').addEventListener('keydown', e => {
    if (e.target.id !== 'edCode') return;
    if (e.key === 'Tab' && !e.shiftKey) { e.preventDefault(); document.execCommand('insertText', false, '    '); }
    else if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') { e.preventDefault(); const s = $('[data-ed="save"]'); if (s) saveEditor(s); }
    else if (e.key === 'Escape') { e.stopPropagation(); }
  });
  addEventListener('beforeunload', e => { if (edPending()) { e.preventDefault(); e.returnValue = ''; } });
}
