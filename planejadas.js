// Janela PLANEJADAS: ordens que começam com 5 (inspeção de válvulas e de rede, pesquisa de vazamento, corretivas e gerais).
// Ficam na coleção "planejadas", separadas das outras: não vão para a tela inicial, para o celular, nem para os alertas.
import { h, aviso, semAcento, br, isoLocal, marca, desenharMarca, larguraMarca, LOGO, msgErro, chave, preencherSelect, mostrar, pode, diaExcel, horaExcel } from './comum.js?v=32';
import * as C from './comum.js?v=32';

export const EH_PLAN = n => /^5\d{6}$/.test(n);
const norm = t => semAcento(String(t || '')).toUpperCase().replace(/\s+/g, ' ').trim();
const texto = t => String(t ?? '').replace(/\s+/g, ' ').trim().toUpperCase();
const num = n => n.toLocaleString('pt-BR'), pl = (n, um, varios) => `${num(n)} ${n === 1 ? um : varios}`;
const MESES = ['JANEIRO', 'FEVEREIRO', 'MARCO', 'ABRIL', 'MAIO', 'JUNHO', 'JULHO', 'AGOSTO', 'SETEMBRO', 'OUTUBRO', 'NOVEMBRO', 'DEZEMBRO'], NOMES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];
const nomeMes = m => m ? `${NOMES[+m.slice(5) - 1]} de ${m.slice(0, 4)}` : '', fimDoMes = m => m ? isoLocal(new Date(+m.slice(0, 4), +m.slice(5), 0)) : '';

/* ---------- dados ---------- */
const col = () => C.F.collection(C.db, 'planejadas'), refP = id => C.F.doc(C.db, 'planejadas', id), idP = os => 'os_' + os;
const ler = s => s.docs.map(d => ({ id: d.id, ...d.data(), plan: true }));
// Basta a data de término: foto ou papel nem sempre trazem o horário.
export const selarPlan = (d, antes) => ({ ...d, executado: d.termino ? 'Sim' : '', encerrado_em: d.termino ? antes || new Date().toISOString() : null });
export const refPlan = refP;
export async function buscarPlan(numeros) {
  const n = [...new Set(numeros.filter(EH_PLAN))], q = [], l = [];
  for (let i = 0; i < n.length; i += 30) q.push(C.F.query(col(), C.F.where('os', 'in', n.slice(i, i + 30))));
  for (let i = 0; i < q.length; i += 10) for (const s of await Promise.all(q.slice(i, i + 10).map(x => C.F.getDocsFromServer(x)))) l.push(...ler(s));
  return l;
}
// Para a medição: as executadas no período e as que o cliente mediu.
export async function planDaMedicao(a, b, numeros) {
  const l = ler(await C.F.getDocsFromServer(C.F.query(col(), C.F.where('termino', '>=', a), C.F.where('termino', '<=', b)))), tem = new Set(l.map(o => o.os));
  return [...l, ...await buscarPlan(numeros.filter(n => !tem.has(n)))];
}
async function lotes(l, fn) { for (let i = 0; i < l.length; i += 400) { const b = C.F.writeBatch(C.db); l.slice(i, i + 400).forEach(x => fn(b, x)); await b.commit(); } }
const situacaoP = (o, hoje = isoLocal()) => o.termino ? 'sim' : hoje > (o.prog || fimDoMes(o.mes)) ? 'alerta' : 'aberto';
const SIT = { sim: 'Executada', alerta: 'Atrasada', aberto: 'Em aberto' };

/* ---------- leitura ---------- */
const VALVULA = /\b[VP]\s?B\s?[A-Z]{0,3}\s?\d+\s*\/\s*\d+\b/;
function tipoPlan(t, local) {
  const n = norm(t), j = `${n} ${norm(local)}`;
  if (/PESQ.*VAZ/.test(n)) return 'PESQUISA DE VAZAMENTO';
  if (/INSP.*FAIXA/.test(n)) return 'INSPEÇÃO DE FAIXA';
  if (/INSP.*REDE/.test(n)) return 'INSPEÇÃO DE REDE';
  if (/\b[VP]BRS|VALVULA/.test(j) && (!n || /INSP/.test(n))) return 'INSPEÇÃO DE VÁLVULA';
  return n ? texto(t) : /REDE/.test(j) ? 'INSPEÇÃO DE REDE' : 'NÃO INFORMADO';
}
// Descobre o mês pelo nome do arquivo, como "ORDENS_PLANEJ_DEZEMBRO_ENGEMONT_26".
function mesDoNome(nome) {
  const n = norm(nome).replace(/\.[A-Z]+$/, ''), i = MESES.findIndex(m => n.includes(m)); if (i < 0) return '';
  const a = (n.match(/(?<!\d)20(\d{2})(?!\d)/) || n.match(/(?<!\d)(\d{2})(?!\d)(?!.*(?<!\d)\d{2}(?!\d))/) || [])[1];
  return `20${a || String(new Date().getFullYear()).slice(2)}-${String(i + 1).padStart(2, '0')}`;
}
// Ordem de manutenção em PDF (corretiva ou geral). Devolve null se a página não for uma.
export function lerManutencao(itens, { lerData, cidadeCerta }) {
  const l = itens.filter(i => i.str?.trim()).map(i => ({ t: i.str.trim().replace(/\s+/g, ' '), x: i.transform[4], y: i.transform[5] })), acha = r => l.find(i => r.test(norm(i.t)));
  const cab = acha(/^ORDEM DE MANUTENCAO$/), rot = acha(/^ORDEM:$/); if (!cab || !rot || !acha(/^TEXTO DESCRITIVO$/)) return null;
  const os = l.filter(i => i.x > rot.x && rot.y - i.y > 0 && rot.y - i.y < 45).map(i => i.t.replace(/\D/g, '')).find(EH_PLAN); if (!os) return null;
  const abaixo = (r, alt) => { const c = acha(r); return c ? l.filter(i => i !== c && c.y - i.y > 3 && c.y - i.y < alt && Math.abs(i.x - c.x) < 8).sort((a, b) => b.y - a.y).map(i => i.t) : []; };
  const loc = abaixo(/^LOCALIZACAO$/, 58).filter(t => !/^(OPERACAO|DESCRICAO)$/.test(norm(t))), classe = norm(l.filter(i => cab.y - i.y > 4 && cab.y - i.y < 20 && Math.abs(i.x - cab.x) < 60)[0]?.t);
  const cid = loc.length > 1 ? cidadeCerta(loc.at(-1).replace(/^[-\s]+/, '')) : '', local = loc[0] || '', rua = loc.slice(1, -1).join(' ').replace(/\s+,/g, ',').replace(/[\s,-]+$/, ''), desc = abaixo(/^DESCRICAO$/, 20)[0] || '', prog = lerData((abaixo(/^INICIO PROGRAMADO:$/, 18)[0] || '').slice(0, 10)) || '';
  return { os, cidade: cid, tipo: texto(desc) || 'NÃO INFORMADO', classe: classe.replace('MANUTENCAO ', '') || '', local: texto(local), rua: texto(rua), equip: (abaixo(/^EQUIPAMENTO:$/, 18)[0] || '').split(' - ')[0].replace(/\D/g, ''), obs: texto(abaixo(/^TEXTO DESCRITIVO$/, 14)[0]), prog, mes: prog.slice(0, 7), origem: 'PDF' };
}

/* ---------- janela ---------- */
export function telaPlanejadas(p) {
  const { ocupado, pronto, campo, carregarXLSX, carregarPDF, ligarArquivos, ehPDF, dono, xl } = p, { osDe, lerData, cidadeCerta, colunas, pega } = xl;
  let mes = isoLocal().slice(0, 7), soAbertas = false, dados = [], pronta = false, parar = () => {}, lim = 200, fora = 0;
  const f = { cid: '', tipo: '', sit: '', tec: '', q: '' }, marcadas = new Set();
  const mudarFiltro = () => { lim = 200; marcadas.clear(); lista(); };
  const quando = h('input', { type: 'month', value: mes, 'aria-label': 'Mês', style: 'width:180px', onchange: () => { if (quando.value) { mes = quando.value; soAbertas = false; carregar(); } } });
  const cards = h('div', { class: 'grupos cid' }), corpo = h('tbody', {}), mais = h('div', {}), outras = h('div', {}), pe = h('div', { class: 'pe' }), titulo = h('span', { class: 'dica', style: 'margin:0' });
  const tipo = h('select', { 'aria-label': 'Tipo', onchange: () => { f.tipo = tipo.value; mudarFiltro(); } }), tec = h('select', { 'aria-label': 'Técnico', onchange: () => { f.tec = tec.value; mudarFiltro(); } });
  const sit = h('select', { 'aria-label': 'Situação', onchange: () => { f.sit = sit.value; mudarFiltro(); } }, [['', 'Todas as situações'], ['falta', 'Só as que faltam'], ['alerta', 'Só as atrasadas'], ['sim', 'Só as executadas']].map(([v, r]) => h('option', { value: v }, r)));
  const busca = h('input', { placeholder: 'Buscar O.S, válvula ou rua', 'aria-label': 'Buscar', style: 'width:240px', oninput: () => { f.q = busca.value; mudarFiltro(); } });
  const todasCx = h('input', { type: 'checkbox', 'aria-label': 'Selecionar todas as listadas', onchange: () => { marcadas.clear(); if (todasCx.checked) filtradas().forEach(o => marcadas.add(o.id)); lista(); } });

  const base = () => dados.filter(o => { const s = situacaoP(o), q = norm(f.q); return (!f.tipo || o.tipo === f.tipo) && (!f.tec || o.tecnico === f.tec) && (!f.sit || (f.sit === 'falta' ? s !== 'sim' : s === f.sit)) && (!q || `${o.os} ${norm(o.local)} ${norm(o.rua)} ${norm(o.obs)}`.includes(q)); });
  // Mesma rua junta, sem contar "RUA", "R", "AV", para o técnico não voltar ao mesmo lugar.
  const ruaDe = o => norm(o.rua).replace(/[.,]/g, ' ').replace(/^\s*(RUA|R|AVENIDA|AV|ALAMEDA|AL|TRAVESSA|TV|PRACA|ESTRADA|EST|RODOVIA|ROD)\s+/, '').replace(/\s+/g, ' ').trim() || 'ZZZ';
  const ordenarP = l => [...l].sort((a, b) => (a.cidade || '').localeCompare(b.cidade || '', 'pt-BR') || ruaDe(a).localeCompare(ruaDe(b), 'pt-BR', { numeric: true }) || String(a.local).localeCompare(String(b.local), 'pt-BR', { numeric: true }) || a.os.localeCompare(b.os));
  const filtradas = () => ordenarP(base().filter(o => !f.cid || chave(o.cidade) === chave(f.cid)));

  function lista() {
    const b = base(), porCid = new Map(); for (const o of dados) { const c = o.cidade || 'SEM CIDADE'; if (!porCid.has(c)) porCid.set(c, [0, 0]); const x = porCid.get(c); x[1]++; if (o.termino) x[0]++; }
    const cartao = (c, r, [feitas, tot]) => h('button', { type: 'button', 'aria-pressed': String(f.cid === c), onclick: () => { f.cid = f.cid === c ? '' : c; mudarFiltro(); } }, h('strong', {}, `${num(feitas)} de ${num(tot)}`), h('span', {}, r), h('i', { class: 'barra' }, h('i', { style: `width:${tot ? Math.round(feitas * 100 / tot) : 0}%` })));
    cards.replaceChildren(cartao('', 'Todas as cidades', [dados.filter(o => o.termino).length, dados.length]), ...[...porCid].sort((x, y) => x[0].localeCompare(y[0], 'pt-BR')).map(([c, v]) => cartao(c, c, v)));
    const op = k => [...new Set(dados.map(o => o[k]).filter(Boolean))].sort((x, y) => x.localeCompare(y, 'pt-BR')); preencherSelect(tipo, op('tipo'), 'Todos os tipos'); preencherSelect(tec, op('tecnico'), 'Todos os técnicos');
    const l = filtradas(), hoje = isoLocal(); for (const id of [...marcadas]) if (!l.some(o => o.id === id)) marcadas.delete(id);
    todasCx.checked = l.length > 0 && marcadas.size === l.length;
    corpo.replaceChildren(...(l.length ? l.slice(0, lim).map(o => { const s = situacaoP(o, hoje); return h('tr', { class: s === 'alerta' ? 'alerta' : '' },
      h('td', {}, h('input', { type: 'checkbox', checked: marcadas.has(o.id), 'aria-label': `Selecionar a O.S ${o.os}`, onchange: e => { if (e.target.checked) marcadas.add(o.id); else marcadas.delete(o.id); todasCx.checked = marcadas.size === l.length; botoes(); } })),
      h('td', {}, h('span', { class: 'tag ' + s }, SIT[s])), h('td', { class: 'nq' }, h('button', { type: 'button', class: 'lk', title: pode('executar') ? 'Editar' : 'Ver', onclick: () => editarPlan(o) }, o.os)), h('td', {}, o.cidade || '-'), h('td', {}, o.tipo, o.obs && o.obs !== o.tipo ? h('div', { class: 'dif' }, o.obs) : null),
      h('td', { class: 'nq' }, o.local), h('td', {}, o.rua), h('td', { class: 'nq' }, o.prog ? br(o.prog) : 'no mês'), h('td', { class: 'nq' }, br(o.termino)), h('td', {}, o.tecnico)); })
      : [h('tr', {}, h('td', { colSpan: 10, class: 'vazio' }, !pronta ? 'Carregando...' : dados.length ? 'Nenhuma ordem neste filtro.' : soAbertas ? 'Nenhuma planejada em aberto.' : `Nenhuma planejada em ${nomeMes(mes)}. Clique em Incluir para importar a planilha.`))]));
    mais.replaceChildren(...(l.length > lim ? [h('button', { class: 'btn2', type: 'button', onclick: () => { lim += 300; lista(); } }, `Mostrar mais (${num(l.length - lim)})`)] : []));
    titulo.textContent = soAbertas ? 'Em aberto, de todos os meses' : nomeMes(mes); botoes(b);
  }
  const alvo = () => { const l = filtradas(); return marcadas.size ? l.filter(o => marcadas.has(o.id)) : l; };
  const bIncluir = h('button', { class: 'btn', type: 'button', onclick: () => telaIncluir() }, 'Incluir');
  const bPreen = h('button', { class: 'btn2', type: 'button', onclick: () => preencher(alvo()) });
  const bImp = h('button', { class: 'btn2', type: 'button', onclick: () => imprimir(alvo()) });
  const bRel = h('button', { class: 'btn2', type: 'button', onclick: () => ocupado(bRel, () => relatorioP(alvo())) }, 'Relatório');
  const bExc = h('button', { class: 'btn2', type: 'button', style: 'color:var(--alerta)', onclick: () => excluirVarias(alvo()) });
  function botoes() {
    const n = marcadas.size, falta = alvo().filter(o => !o.termino || (f.sit === 'sim')).length;
    bPreen.textContent = `Executar selecionadas (${num(n)})`; bPreen.disabled = !n; bImp.textContent = `Imprimir lista (${num(falta)})`; bImp.disabled = !falta; bRel.disabled = !dados.length; bExc.textContent = `Excluir selecionadas (${num(n)})`; bExc.hidden = !n || !dono();
  }
  pe.append(...[pode('incluir') && bIncluir, pode('executar') && bPreen, bImp, bRel, bExc, h('button', { class: 'btn2', type: 'button', style: 'margin-left:auto', onclick: () => d.close() }, 'Fechar')].filter(Boolean));

  function carregar() {
    parar(); dados = []; pronta = false; marcadas.clear(); lim = 200; outras.replaceChildren(); lista();
    let contou = false;
    parar = C.F.onSnapshot(C.F.query(col(), soAbertas ? C.F.where('executado', '==', '') : C.F.where('mes', '==', mes)), s => {
      dados = ler(s); pronta = true; lista();
      if (!contou && !soAbertas) { contou = true; C.F.getCountFromServer(C.F.query(col(), C.F.where('executado', '==', ''))).then(r => {
        fora = r.data().count - dados.filter(o => !o.termino).length;
        outras.replaceChildren(...(fora > 0 ? [h('button', { class: 'btn2', type: 'button', onclick: () => { soAbertas = true; carregar(); } }, `Ver ${pl(fora, 'em aberto', 'em aberto')} de outros meses`)] : []));
      }).catch(e => console.error(e)); }
      if (soAbertas) outras.replaceChildren(h('button', { class: 'btn2', type: 'button', onclick: () => { soAbertas = false; carregar(); } }, `Voltar para ${nomeMes(mes)}`));
    }, e => { console.error(e); pronta = true; lista(); aviso('Planejadas', e?.code === 'permission-denied' ? 'O Firebase não autorizou. Confira se as regras novas (Versão 7) foram publicadas.' : msgErro(e)); });
  }

  /* ---------- incluir ---------- */
  async function lerPlanilhas(arqs) {
    await carregarXLSX(); const l = [], ruins = [];
    for (const a of arqs) {
      let wb; try { wb = XLSX.read(await a.arrayBuffer(), { type: 'array', cellStyles: true }); } catch (e) { console.error(e); ruins.push(`${a.name}: não consegui abrir`); continue; }
      let achou = 0;
      for (const nome of wb.SheetNames) for (const row of XLSX.utils.sheet_to_json(wb.Sheets[nome], { skipHidden: true })) {
        const r = colunas(row), os = osDe(pega(r, 'ordem', 'os', 'numerodaordem', 'numerodaos')); if (!EH_PLAN(os)) continue;
        achou++;
        const tb = pega(r, 'textobreve', 'descricao', 'texto', 'tipo', 'servico'), nl = pega(r, 'nomelista', 'nomedelista', 'valvula', 'nome'), local = texto(nl) || (norm(tb).match(VALVULA) || [''])[0], prog = lerData(pega(r, 'iniciodesejado', 'datadeinicio', 'inicioprogramado', 'dataprogramada', 'inicio', 'data')) || '';
        l.push({ os, cidade: cidadeCerta(pega(r, 'local', 'cidade', 'municipio')), tipo: tipoPlan(tb, nl), classe: 'PLANEJADA', local, rua: texto(pega(r, 'rua', 'endereco')), equip: osDe(pega(r, 'equipamento')), obs: '', prog, mes: prog.slice(0, 7), origem: 'EXCEL', semTipo: !String(tb).trim() && !VALVULA.test(norm(nl)) });
      }
      if (!achou) ruins.push(`${a.name}: nenhuma ordem que comece com 5`);
    }
    return { l, ruins };
  }
  async function lerManutencoes(arqs) {
    const m = await carregarPDF(), l = [], ruins = [];
    for (const a of arqs) {
      let achou = 0;
      try { const doc = await m.getDocument({ data: new Uint8Array(await a.arrayBuffer()), isEvalSupported: false, verbosity: 0 }).promise; for (let i = 1; i <= doc.numPages; i++) { const o = lerManutencao((await (await doc.getPage(i)).getTextContent()).items, { lerData, cidadeCerta }); if (o) { l.push(o); achou++; } } await doc.destroy(); }
      catch (e) { console.error(e); ruins.push(`${a.name}: não consegui abrir`); continue; }
      if (!achou) ruins.push(`${a.name}: não é uma ordem de manutenção que comece com 5`);
    }
    return { l, ruins };
  }
  function telaIncluir() {
    const arq = h('input', { type: 'file', multiple: true, accept: '.xlsx,.xls,.csv,.pdf,application/pdf', hidden: true, onchange: () => { usar([...arq.files]); arq.value = ''; } });
    const miolo = h('div', { class: 'miolo' }), rod = h('div', { class: 'pe' }), jan = h('dialog', { class: 'grande fixa ordem' }, miolo, rod), fechar = () => h('button', { class: 'btn2 fim', type: 'button', onclick: () => jan.close() }, 'Fechar');
    let lendo = false;
    const inicio = () => { miolo.replaceChildren(h('h3', {}, 'Incluir planejadas'), h('div', { class: 'solta' }, h('b', {}, 'Cole ou arraste a planilha do mês ou os PDFs aqui'), h('span', {}, 'A planilha é lida em todas as abas. Pode juntar planilha e PDF.'), h('button', { class: 'btn', type: 'button', onclick: () => arq.click() }, 'Escolher arquivos'), arq)); rod.replaceChildren(fechar()); };
    async function usar(arqs) {
      const pdf = arqs.filter(ehPDF), xls = arqs.filter(a => /\.(xlsx?|csv)$/i.test(a.name)); if (!pdf.length && !xls.length) return aviso('Arquivo não aceito', 'Use a planilha do Excel ou o PDF da ordem de manutenção.');
      if (lendo) return; lendo = true; miolo.replaceChildren(h('h3', {}, 'Incluir planejadas'), h('p', {}, 'Lendo os arquivos...'));
      try {
        const a = xls.length ? await lerPlanilhas(xls) : { l: [], ruins: [] }, b = pdf.length ? await lerManutencoes(pdf) : { l: [], ruins: [] };
        // O mesmo número em dois arquivos vale uma vez: fica o PDF, que é mais completo.
        const l = [...new Map([...a.l, ...b.l].map(o => [o.os, o])).values()], ruins = [...a.ruins, ...b.ruins];
        if (!l.length) { inicio(); return aviso('Nada para incluir', ruins.slice(0, 8).join('\n') || 'Nenhuma ordem encontrada.'); }
        conferir(l, ruins, xls.map(x => mesDoNome(x.name)).find(Boolean) || mes);
      } catch (e) { console.error(e); inicio(); aviso('Não foi possível ler', e?.code ? msgErro(e) : 'Confira a internet e tente de novo.'); } finally { lendo = false; }
    }
    function conferir(l, ruins, m0) {
      const semMes = l.filter(o => !o.mes), m = campo('Mês das ordens sem data', { type: 'month', value: m0, required: true });
      const ver = l.filter(o => !o.cidade || o.semTipo || o.tipo === 'NÃO INFORMADO' || o.origem === 'PDF'), linhas = new Map();
      const tb = new Map(); for (const o of l) { const k = `${o.cidade || 'SEM CIDADE'}|${o.tipo}`; tb.set(k, (tb.get(k) || 0) + 1); }
      const bloco = o => {
        const c = { os: campo('O.S', { value: o.os, disabled: true }), cidade: campo('Cidade', { value: o.cidade, list: 'cidades' }), tipo: campo('Tipo', { value: o.tipo }), prog: campo('Data programada', { type: 'date', value: o.prog }), local: campo('Válvula ou local', { value: o.local }), rua: campo('Endereço', { value: o.rua }, 'cheia'), obs: campo('Observação', { value: o.obs }) };
        const marcar = () => { c.cidade.i.classList.toggle('falta', !cidadeCerta(c.cidade.i.value)); c.tipo.i.classList.toggle('falta', !!o.semTipo || !c.tipo.i.value.trim() || c.tipo.i.value === 'NÃO INFORMADO'); }; marcar();
        const el = h('div', { class: 'lida', oninput: e => { if (e.target === c.tipo.i) o.semTipo = false; marcar(); } }, h('div', { class: 'g' }, Object.values(c).map(x => x.el)), h('button', { type: 'button', class: 'tirar', onclick: () => { linhas.delete(o); l.splice(l.indexOf(o), 1); el.remove(); conta(); } }, 'Retirar da lista'));
        linhas.set(o, () => ({ ...o, cidade: cidadeCerta(c.cidade.i.value), tipo: texto(c.tipo.i.value) || 'NÃO INFORMADO', prog: c.prog.i.value, mes: c.prog.i.value.slice(0, 7), local: texto(c.local.i.value), rua: texto(c.rua.i.value), obs: texto(c.obs.i.value) })); return el;
      };
      const btn = h('button', { class: 'btn', type: 'button', onclick: () => ocupado(btn, async () => { await gravar(l.map(o => { const x = linhas.has(o) ? linhas.get(o)() : { ...o }; return { ...x, mes: x.mes || m.i.value }; })); }).then(conta) });
      const conta = () => { btn.textContent = `Incluir ${pl(l.length, 'ordem', 'ordens')}`; btn.disabled = !l.length; }; conta();
      miolo.replaceChildren(h('h3', {}, 'Conferir antes de incluir'), semMes.length ? h('div', { class: 'g' }, m.el) : '', ruins.length ? h('p', { class: 'dica', style: 'color:var(--alerta)' }, h('b', {}, 'Não lidos: '), ruins.slice(0, 5).join(' | ')) : '',
        l.length > ver.length ? h('table', { class: 'resumo-p' }, h('thead', {}, h('tr', {}, ['CIDADE', 'TIPO', 'ORDENS'].map(x => h('th', {}, x)))), h('tbody', {}, [...tb].sort().map(([k, n]) => h('tr', {}, ...k.split('|').map(x => h('td', {}, x)), h('td', {}, num(n)))))) : '',
        ver.length ? h('p', { class: 'dica', style: 'margin-top:14px' }, h('b', {}, `Confira ${ver.length === 1 ? 'esta ordem' : `estas ${ver.length} ordens`}. `), 'Os campos em vermelho estão vazios ou o arquivo não informou.') : '', ...ver.map(bloco));
      rod.replaceChildren(btn, h('button', { class: 'btn2', type: 'button', onclick: inicio }, 'Voltar'), fechar());
      async function gravar(tudo) {
        const sem = tudo.filter(o => !o.cidade); if (sem.length) return aviso('Falta a cidade', `Preencha a cidade ou retire da lista:\n\n${sem.slice(0, 10).map(o => 'O.S ' + o.os).join('\n')}`);
        if (tudo.some(o => !o.mes)) return aviso('Falta o mês', 'Escolha o mês das ordens que vieram sem data.');
        if (!await pronto()) return;
        const ja = new Set((await buscarPlan(tudo.map(o => o.os))).map(o => o.os)), novas = tudo.filter(o => !ja.has(o.os)), agora = new Date().toISOString();
        await lotes(novas, (b, o) => b.set(refP(idP(o.os)), { os: o.os, cidade: o.cidade, tipo: o.tipo, classe: o.classe || '', local: o.local || '', rua: o.rua || '', equip: o.equip || '', obs: o.obs || '', prog: o.prog || '', mes: o.mes, inicio: '', hora_inicio: '', termino: '', hora_termino: '', tecnico: '', executado: '', encerrado_em: null, criado_em: agora, origem: o.origem }));
        jan.close(); const ms = [...new Set(novas.map(o => o.mes))]; if (ms.length === 1 && (ms[0] !== mes || soAbertas)) { mes = ms[0]; quando.value = mes; soAbertas = false; carregar(); }
        aviso(novas.length ? 'Planejadas incluídas' : 'Nada novo', `${pl(novas.length, 'ordem incluída', 'ordens incluídas')}${ms.length === 1 ? ` em ${nomeMes(ms[0])}` : ''}.${ms.length > 1 ? ms.sort().map(m => `\n${nomeMes(m)}: ${num(novas.filter(o => o.mes === m).length)}`).join('') : ''}${ja.size ? `\n${pl(ja.size, 'já existia e não foi gravada de novo', 'já existiam e não foram gravadas de novo')}.` : ''}`);
      }
    }
    ligarArquivos(jan, usar); inicio(); mostrar(jan);
  }

  /* ---------- executar, editar e excluir ---------- */
  function preencher(l) {
    const c = { termino: campo('Data em que foi executada', { type: 'date', value: isoLocal(), max: isoLocal(), required: true }), tecnico: campo('Técnico', { list: 'tecnicos' }) };
    const btn = h('button', { class: 'btn', form: 'fPreen' }, `Executar ${pl(l.length, 'ordem', 'ordens')}`), feitas = l.filter(o => o.termino).length;
    const j = h('dialog', {}, h('h3', {}, 'Executar selecionadas'), feitas ? h('p', { class: 'dica' }, `${pl(feitas, 'já estava executada e vai', 'já estavam executadas e vão')} ficar com a data nova.`) : '', h('form', { id: 'fPreen', onsubmit: e => { e.preventDefault(); ocupado(btn, async () => {
      if (!await pronto()) return; const t = c.tecnico.i.value.trim().toUpperCase(), dt = c.termino.i.value;
      await lotes(l, (b, o) => { const ini = o.inicio && o.inicio <= dt ? o.inicio : dt; b.update(refP(o.id), selarPlan({ termino: dt, inicio: ini, ...(t ? { tecnico: t } : {}) }, o.encerrado_em)); });
      marcadas.clear(); j.close(); lista();
    }); } }, h('div', { class: 'g' }, c.termino.el, c.tecnico.el)), h('div', { class: 'linha' }, btn, h('button', { class: 'btn2', type: 'button', onclick: () => j.close() }, 'Cancelar')));
    mostrar(j);
  }
  function editarPlan(o) { editorPlan(p, o); }
  async function excluirVarias(l) {
    if (!await aviso('Excluir planejadas', `Excluir ${pl(l.length, 'ordem', 'ordens')}? O relatório completo delas é baixado antes, para ficar de arquivo. Depois não dá para desfazer.`, [['Baixar e continuar', true], ['Cancelar', false]])) return;
    try { await relatorioP(l, 'Planejadas_antes_de_excluir'); if (!await pronto() || !await aviso('Confirmar', `O relatório foi para a pasta Downloads. Excluir agora ${pl(l.length, 'ordem', 'ordens')}?`, [['Excluir', true], ['Cancelar', false]])) return; await lotes(l, (b, o) => b.delete(refP(o.id))); marcadas.clear(); aviso('Excluídas', `${pl(l.length, 'ordem excluída', 'ordens excluídas')}.`); }
    catch (e) { console.error(e); aviso('Não foi possível excluir', msgErro(e)); }
  }

  /* ---------- relatório e impressão ---------- */
  async function relatorioP(l, nome = 'Planejadas') {
    await carregarXLSX();
    const ws = XLSX.utils.aoa_to_sheet([['O.S', 'MÊS', 'CIDADE', 'TIPO', 'VÁLVULA OU LOCAL', 'ENDEREÇO', 'EQUIPAMENTO', 'PROGRAMADA', 'INÍCIO', 'horario inicio', 'TÉRMINO', 'horario termino', 'SITUAÇÃO', 'TÉCNICO', 'OBSERVAÇÃO'],
      ...l.map(o => [o.os, nomeMes(o.mes), o.cidade, o.tipo, o.local, o.rua, o.equip, diaExcel(o.prog), diaExcel(o.inicio), horaExcel(o.hora_inicio), diaExcel(o.termino), horaExcel(o.hora_termino), SIT[situacaoP(o)], o.tecnico, o.obs])]);
    ws['!cols'] = [10, 18, 22, 28, 26, 44, 14, 13, 12, 14, 12, 15, 12, 26, 44].map(wch => ({ wch })); ws['!autofilter'] = { ref: `A1:O${l.length + 1}` };
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Planejadas'); XLSX.writeFile(wb, `${nome}_${soAbertas ? 'em_aberto' : mes}.xlsx`);
  }
  function imprimir(tudo) {
    // Sai só o que falta fazer. Com o filtro "Só as executadas", saem as executadas.
    const l = f.sit === 'sim' ? tudo : tudo.filter(o => !o.termino), w = open('', '_blank'); if (!w) return aviso('Imprimir', 'O navegador bloqueou a janela. Permita janelas para este site e tente de novo.');
    const esc = t => String(t ?? '').replace(/[&<>"]/g, x => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[x]), por = new Map(); for (const o of l) { if (!por.has(o.cidade)) por.set(o.cidade, []); por.get(o.cidade).push(o); }
    const c = document.createElement('canvas'); c.height = 135; c.width = Math.ceil(larguraMarca(135)); desenharMarca(c.getContext('2d'), 0, 0, 135); const logo = c.toDataURL('image/png');
    const curto = o => o.tipo.replace('INSPEÇÃO DE ', 'INSP. ').replace('PESQUISA DE ', 'PESQ. ');
    w.document.write(`<!doctype html><html lang="pt-BR"><title>Planejadas ${esc(soAbertas ? 'em aberto' : nomeMes(mes))}</title><style>@page{size:A4 landscape;margin:9mm 9mm 11mm}*{box-sizing:border-box}body{margin:0;font:10.5pt Arial,sans-serif;color:#111827}section{break-after:page}section:last-child{break-after:auto}
.cab{display:flex;justify-content:space-between;align-items:center;border-bottom:3px solid #B91C1C;padding-bottom:6px}.cab img{height:17px}.cab img+img{height:13px}h1{font-size:14pt;margin:8px 0 6px}.cp{display:flex;gap:18px;margin-bottom:8px}.cp span{flex:1;border-bottom:1px solid #6B7280;padding-bottom:2px}
table{width:100%;border-collapse:collapse;table-layout:fixed}thead{display:table-header-group}tr{break-inside:avoid}th{background:#E4E7EB;font-size:9pt;text-align:left}th,td{border:1px solid #9CA3AF;padding:4px 6px;height:27px;vertical-align:middle;overflow-wrap:anywhere}td.c{text-align:center}i{display:inline-block;width:14px;height:14px;border:1.5px solid #111827;border-radius:3px}small{display:block;color:#4B5563;font-size:8.5pt}
*{-webkit-print-color-adjust:exact;print-color-adjust:exact}</style>` + [...por].map(([cid, x]) => `<section><div class="cab"><img src="${logo}"><img src="${LOGO}"></div><h1>${esc(cid)} · ${esc(soAbertas ? 'em aberto' : nomeMes(mes))} · ${pl(x.length, 'ordem', 'ordens')}</h1><div class="cp"><span>Técnico: ${esc(f.tec)}</span><span>Data:</span></div>
<table><colgroup><col style="width:4%"><col style="width:8%"><col style="width:13%"><col style="width:13%"><col style="width:28%"><col style="width:8%"><col style="width:17%"><col style="width:9%"></colgroup><thead><tr><th></th><th>O.S</th><th>TIPO</th><th>VÁLVULA</th><th>ENDEREÇO</th><th>DATA</th><th>SITUAÇÃO ENCONTRADA</th><th>VISTO</th></tr></thead><tbody>${x.map(o => `<tr><td class="c"><i></i></td><td><b>${esc(o.os)}</b></td><td>${esc(curto(o))}</td><td><b>${esc(o.local)}</b></td><td>${esc(o.rua) || '-'}${o.obs && o.obs !== o.tipo ? `<small>${esc(o.obs)}</small>` : ''}</td><td>${o.termino ? br(o.termino) : ''}</td><td></td><td></td></tr>`).join('')}</tbody></table></section>`).join('') + '</html>');
    w.document.close(); setTimeout(() => { try { w.focus(); w.print(); } catch { } }, 700);
  }

  const d = h('dialog', { class: 'medicao plan' }, h('div', { class: 'topo' }, marca(), h('h3', {}, 'Planejadas'), titulo, quando),
    h('div', { class: 'med-corpo' }, cards, h('div', { class: 'linha fil' }, tipo, sit, tec, busca, outras), h('div', { class: 'tabmed' }, h('table', {}, h('thead', {}, h('tr', {}, h('th', {}, todasCx), ['SITUAÇÃO', 'O.S', 'CIDADE', 'TIPO', 'VÁLVULA OU LOCAL', 'ENDEREÇO', 'PROGRAMADA', 'EXECUTADA', 'TÉCNICO'].map(x => h('th', {}, x)))), corpo)), mais), pe);
  mostrar(d, () => parar()); carregar();
}

// Janela de uma ordem planejada. Também é aberta pela Medição, no botão Corrigir. "depois" recebe a ordem salva, ou null se foi excluída.
export function editorPlan({ ocupado, pronto, campo, xl }, o, depois) {
  const soVer = !pode('executar'), c = { cidade: campo('Cidade', { value: o.cidade || '', list: 'cidades' }), tipo: campo('Tipo', { value: o.tipo || '' }), prog: campo('Data programada', { type: 'date', value: o.prog || '' }), mes: campo('Mês', { type: 'month', value: o.mes || '', required: true }), local: campo('Válvula ou local', { value: o.local || '' }), equip: campo('Equipamento', { value: o.equip || '' }), rua: campo('Endereço', { value: o.rua || '' }, 'cheia'),
    inicio: campo('Início', { type: 'date', value: o.inicio || '' }), hora_inicio: campo('Horário início', { type: 'time', value: o.hora_inicio || '' }), termino: campo('Término', { type: 'date', value: o.termino || '' }), hora_termino: campo('Horário término', { type: 'time', value: o.hora_termino || '' }), tecnico: campo('Técnico', { value: o.tecnico || '', list: 'tecnicos' }, 'cheia'), obs: campo('Observação', { value: o.obs || '' }, 'cheia') };
  if (soVer) Object.values(c).forEach(x => { x.i.disabled = true; });
  const btn = h('button', { class: 'btn', form: 'fPlan', hidden: soVer }, 'Salvar');
  const j = h('dialog', { class: 'grande fixa ordem' }, h('div', { class: 'miolo' }, h('h3', {}, `O.S ${o.os}`), h('p', { class: 'dica' }, soVer ? 'Seu acesso pode ver esta ordem, mas não alterar.' : 'Com a data de término, a ordem fica executada. Para reabrir, apague o término.'), h('form', { id: 'fPlan', onsubmit: e => { e.preventDefault(); if (soVer) return; ocupado(btn, async () => {
    const n = Object.fromEntries(Object.entries(c).map(([k, x]) => [k, x.i.value.trim()])); for (const k of ['tipo', 'local', 'rua', 'tecnico', 'obs']) n[k] = texto(n[k]); n.cidade = xl.cidadeCerta(n.cidade); if (n.prog) n.mes = n.prog.slice(0, 7);
    if (!n.cidade) return aviso('Falta a cidade', 'Escolha a cidade da ordem.'); if (n.inicio && n.termino && n.termino < n.inicio) return aviso('Confira as datas', 'O término está antes do início.');
    if (!await pronto()) return; Object.assign(n, selarPlan(n, o.encerrado_em)); await C.F.updateDoc(refP(o.id), n); j.close(); depois?.({ ...o, ...n });
  }); } }, h('div', { class: 'g' }, Object.values(c).map(x => x.el)))),
    h('div', { class: 'pe' }, btn, pode('excluir') && h('button', { class: 'btn2', type: 'button', style: 'color:var(--alerta)', onclick: async () => {
      if (!await pronto() || !await aviso('Excluir ordem', `Excluir a O.S ${o.os}? Não dá para desfazer.`, [['Excluir', true], ['Cancelar', false]])) return;
      try { await C.F.deleteDoc(refP(o.id)); j.close(); depois?.(null); } catch (e) { aviso('Não foi possível excluir', msgErro(e)); }
    } }, 'Excluir ordem'), h('button', { class: 'btn2 fim', type: 'button', onclick: () => j.close() }, 'Fechar')));
  mostrar(j);
}
