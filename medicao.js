// Janela MEDIÇÃO: compara as ordens encerradas do sistema com a planilha de medição do cliente, pelo número da O.S.
// A planilha é lida só neste computador. Nome e endereço de cliente não são lidos nem gravados.
import { h, aviso, semAcento, br, diaExcel, marca, desenharMarca, larguraMarca, LOGO, fechada, msgErro, chave, EU, preencherSelect } from './comum.js?v=32';
import * as C from './comum.js?v=32';
import { EH_PLAN, planDaMedicao } from './planejadas.js?v=32';

const PDF_URLS = ['https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js', 'https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js'];
const norm = t => semAcento(t).toUpperCase().replace(/[^A-Z0-9]+/g, ' ').trim();
const num = n => Number(n || 0).toLocaleString('pt-BR'), reais = n => Number(n || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
const pl = (n, um, varios) => `${num(n)} ${n === 1 ? um : varios}`;
// Nomes diferentes para o mesmo serviço, no nosso controle e na planilha do cliente.
const TIPOS = [[/RELIG.*INSEG/, 'RELIGAÇÃO INSEGURANÇA'], [/RELIG.*BLOQ|BLOQ/, 'BLOQUEIO TEMPORÁRIO'], [/INDEVIDO/, 'CORTE INDEVIDO - RELIGAÇÃO'], [/RELIG.*4 ?H/, 'RELIGAÇÃO 4H'], [/RELIG.*1 ?DU/, 'CORTE DEVIDO - RELIGAÇÃO 1DU'],
  [/SUSP|INADIMPL|DESATIVA/, 'SUSPENSÃO'], [/TROCA|BRASILIANO/, 'TROCA DE MEDIDOR'], [/RETIRADA/, 'RETIRADA DE MEDIDOR'], [/ACOMP/, 'ACOMPANHAMENTO DE OBRAS'], [/VAZAM/, 'EMERGÊNCIA - VAZAMENTO'], [/FALTA D/, 'EMERGÊNCIA - FALTA DE GÁS'], [/ATENDIMENTO/, 'ATENDIMENTO TÉCNICO'], [/PRESSAO/, 'VERIFICAÇÃO DE PRESSÃO E PCS']];
const mesmoTipo = t => { const n = norm(t); return n ? TIPOS.find(x => x[0].test(n))?.[1] || '' : ''; };
const GRUPOS = { ok: ['Batem', 'sim'], nos: ['Só no nosso controle', 'alerta'], cli: ['Só na planilha do cliente', 'alerta'], div: ['Divergentes', 'alerta'], rep: ['Repetidas', 'alerta'], anu: ['Anuladas', 'nao'], prox: ['Próxima medição', 'nao'] };
const RESOLVER = ['nos', 'cli', 'div', 'rep'];
// Planejada (começa com 5) fica executada só com a data de término. As outras precisam também do horário.
const feita = o => o.plan ? !!o.termino : fechada(o);
const separado = l => { const p = l.filter(x => EH_PLAN(x.os)).length; return p ? [['Emergências e serviços', l.length - p], ['Planejadas', p]] : []; };
const conta = (l, k) => Object.entries(l.reduce((o, r) => { const v = r[k] || 'NÃO INFORMADO'; o[v] = (o[v] || 0) + 1; return o; }, {})).sort((a, b) => a[0].localeCompare(b[0], 'pt-BR'));

/* ---------- planilha do cliente: todas as abas, inclusive linhas escondidas por filtro ---------- */
function lerCliente(wb, { osDe, lerData, cidadeCerta }) {
  const abas = [];
  for (const nome of wb.SheetNames) {
    const m = XLSX.utils.sheet_to_json(wb.Sheets[nome], { header: 1, defval: '' }), i = m.slice(0, 15).findIndex(r => r.some(c => norm(c) === 'ORDEM'));
    if (i < 0) continue;
    const cab = m[i].map(norm), k = cab.indexOf('ORDEM');
    abas.push({ nome, cab, linhas: m.slice(i + 1).filter(r => osDe(r[k])).map(r => Object.fromEntries(cab.map((c, j) => [c, r[j]]))) });
  }
  if (!abas.length) throw { code: 'planilha', message: 'Não encontrei a coluna "Ordem" nesta planilha. Confira se é a planilha de medição do cliente.' };
  const prox = abas.filter(a => /PROX/.test(norm(a.nome))), obra = abas.find(a => a.cab.includes('SUBTOTAL')), outras = abas.filter(a => !prox.includes(a) && a !== obra).sort((a, b) => b.linhas.length - a.linhas.length);
  const geral = outras[0] || obra || prox[0], cidades = outras.slice(1), ordens = new Map(), avisos = [], os = r => osDe(r.ORDEM), y8 = new Set();
  const por = (r, proxima) => {
    const n = os(r), ja = ordens.get(n);
    if (norm(r['TIPO DE NOTA']) === 'Y8') { y8.add(n); return; }
    if (ja) { if (!proxima) ja.vezes++; return; }
    const serv = [r['TXT CODE CODIF'], r.PRIORIDADE].filter(Boolean), tipos = EH_PLAN(n) ? [] : [...new Set(serv.map(mesmoTipo).filter(Boolean))];
    ordens.set(n, { os: n, c: cidadeCerta(r.LOCAL), t: tipos[0] || String(EH_PLAN(n) ? r.DESCRICAO || serv[0] || 'PLANEJADA' : serv[0] || r.DESCRICAO || '').trim().toUpperCase(), tipos, d: lerData(r.INICIOAVAR) || lerData(r['DATA DA NOTA']) || '', fim: lerData(r['DATA ENCERMTO']) || '', anulada: norm(r['STATUS USUARIO']) === 'ANUL', proxima, vezes: 1 });
  };
  geral.linhas.forEach(r => por(r, false));
  if (cidades.length) {
    const nc = new Set(cidades.flatMap(a => a.linhas.map(os))), ng = new Set(geral.linhas.map(os)), so = [...ng].filter(n => !nc.has(n)), extra = new Set([...nc].filter(n => !ng.has(n)));
    const mostra = l => l.slice(0, 10).join(', ') + (l.length > 10 ? '...' : '');
    if (so.length) avisos.push(`${pl(so.length, 'ordem está', 'ordens estão')} na aba ${geral.nome} e não na aba da cidade: ${mostra(so)}`);
    if (extra.size) { avisos.push(`${pl(extra.size, 'ordem está', 'ordens estão')} na aba da cidade e não na aba ${geral.nome}: ${mostra([...extra])}`); cidades.forEach(a => a.linhas.forEach(r => { if (extra.has(os(r))) por(r, false); })); }
  }
  prox.forEach(a => { if (a !== geral) a.linhas.forEach(r => por(r, true)); });
  if (y8.size) avisos.push(`${pl(y8.size, 'ordem do tipo Y8 desconsiderada', 'ordens do tipo Y8 desconsideradas')}: ${[...y8].slice(0, 10).join(', ')}`);
  const n = x => typeof x === 'number' ? x : 0;
  return { ordens: [...ordens.values()], avisos, obra: obra ? { n: obra.linhas.length, h: obra.linhas.reduce((s, r) => s + n(r.QTD), 0), v: obra.linhas.reduce((s, r) => s + n(r.SUBTOTAL), 0) } : null };
}

/* ---------- comparação ---------- */
function comparar(cliente, nossas, de, ate) {
  const por = new Map(nossas.map(o => [o.os, o])), vistas = new Set(), r = [];
  for (const b of cliente) {
    vistas.add(b.os);
    const o = por.get(b.os), dif = [], x = { os: b.os, c: b.c || o?.cidade || '', t: (o?.plan && o.tipo) || b.t || o?.tipo || '', d: b.d || o?.inicio || '', m: '', o };
    if (b.proxima) x.g = 'prox';
    else if (b.vezes > 1) { x.g = 'rep'; x.m = `aparece ${b.vezes} vezes na planilha do cliente, conta uma vez`; }
    else if (b.anulada && !(o && feita(o))) x.g = 'anu';
    else if (!o) x.g = 'cli';
    else {
      if (b.anulada) dif.push('anulada no cliente, encerrada no nosso controle');
      if (!feita(o)) dif.push('em aberto no nosso controle');
      if (b.c && o.cidade && chave(b.c) !== chave(o.cidade)) dif.push(`cidade: nosso ${o.cidade}, cliente ${b.c}`);
      // Nas planejadas, o nome do serviço e a data de início não são comparados: o cliente usa outros textos e a data programada.
      const nt = o.plan ? '' : mesmoTipo(o.tipo); if (nt && b.tipos.length && !b.tipos.includes(nt)) dif.push(`serviço: nosso ${o.tipo}, cliente ${b.t}`);
      if (!o.plan && b.d && o.inicio && b.d !== o.inicio) dif.push(`início: nosso ${br(o.inicio)}, cliente ${br(b.d)}`);
      x.g = dif.length ? 'div' : 'ok'; x.m = dif.join('; ');
    }
    r.push(x);
  }
  for (const o of nossas) if (!vistas.has(o.os) && feita(o) && o.termino >= de && o.termino <= ate) r.push({ os: o.os, c: o.cidade || '', t: o.tipo || '', d: o.inicio || '', g: 'nos', m: '', o });
  return r.sort((a, b) => a.c.localeCompare(b.c, 'pt-BR') || a.os.localeCompare(b.os));
}

/* ---------- arquivos do relatório ---------- */
const nomeArq = m => `Medicao_${m.de}_a_${m.ate}`;
const quando = iso => new Date(iso).toLocaleDateString('pt-BR');
let libs;
export const carregarJsPDF = () => libs ||= (async () => { for (const u of PDF_URLS) await new Promise((ok, no) => document.head.append(h('script', { src: u, onload: ok, onerror: () => no({ code: 'unavailable' }) }))); })().catch(e => { libs = null; throw e; });
export async function pdfMedicao(m) {
  await carregarJsPDF();
  const d = new jspdf.jsPDF(), f = m.lista, s = f.filter(x => x.r), op = { margin: { left: 14, right: 14, bottom: 18 }, styles: { fontSize: 9 }, headStyles: { fillColor: [31, 41, 55] } };
  const k = 8, c = document.createElement('canvas'); c.height = 27 * k; c.width = Math.ceil(larguraMarca(27 * k)); desenharMarca(c.getContext('2d'), 0, 0, 27 * k);
  d.addImage(c.toDataURL('image/png'), 'PNG', 14, 12, 5 * c.width / c.height, 5);
  d.addImage(LOGO, 'PNG', 196 - 5 * 316 / 27, 12, 5 * 316 / 27, 5);
  d.setFillColor(185, 28, 28).rect(14, 20, 182, .8, 'F');
  d.setTextColor(31, 41, 55).setFont('helvetica', 'bold').setFontSize(15).text('Relatório de medição', 14, 30);
  d.setFont('helvetica', 'normal').setFontSize(10).text([`Período: ${br(m.de)} a ${br(m.ate)}`, `Aprovado por ${m.aprovado_por} em ${quando(m.aprovado_em)}`, `${pl(f.length, 'ordem aprovada', 'ordens aprovadas')}, ${num(s.length)} com ressalva`, ...(m.obra ? [`Acompanhamento de obras na planilha do cliente: ${pl(m.obra.n, 'ordem', 'ordens')}, ${num(m.obra.h)} horas, ${reais(m.obra.v)}`.replace(/\u00a0/g, ' ')] : [])], 14, 37);
  const t = (head, body, y) => d.autoTable({ ...op, startY: y ?? d.lastAutoTable.finalY + 6, head: [head], body });
  const gr = separado(f); if (gr.length) t(['Grupo', 'Ordens'], gr.map(([a, b]) => [a, num(b)]), 60);
  t(['Cidade', 'Ordens'], conta(f, 'c').map(([a, b]) => [a, num(b)]), gr.length ? undefined : 60); t(['Serviço', 'Ordens'], conta(f, 't').map(([a, b]) => [a, num(b)]));
  if (s.length) t(['O.S com ressalva', 'Situação', 'Motivo'], s.map(x => [x.os, GRUPOS[x.g][0], x.r]));
  t(['O.S', 'Cidade', 'Serviço', 'Início'], f.map(x => [x.os, x.c, x.t, br(x.d)]));
  const n = d.getNumberOfPages(); for (let i = 1; i <= n; i++) { d.setPage(i); d.setFontSize(8).setTextColor(75, 85, 99).text(`Desenvolvido por GOP   |   Página ${i} de ${n}`, 196, 290, { align: 'right' }); }
  return d;
}
export function excelMedicao(m) {
  const wb = XLSX.utils.book_new(), f = m.lista, por = (n, a, cols) => { const ws = XLSX.utils.aoa_to_sheet(a); ws['!cols'] = cols.map(wch => ({ wch })); XLSX.utils.book_append_sheet(wb, ws, n); };
  por('Resumo', [['OS Control - PRO | Relatório de medição'], ['Período', `${br(m.de)} a ${br(m.ate)}`], ['Aprovado por', m.aprovado_por], ['Data da aprovação', quando(m.aprovado_em)], ['Ordens aprovadas', f.length], ['Com ressalva', f.filter(x => x.r).length],
    ...(m.obra ? [['Obras: ordens (cliente)', m.obra.n], ['Obras: horas (cliente)', m.obra.h], ['Obras: valor R$ (cliente)', { t: 'n', v: m.obra.v, z: '#,##0.00' }]] : []), ...(separado(f).length ? [[], ['GRUPO', 'ORDENS'], ...separado(f)] : []), [], ['CIDADE', 'ORDENS'], ...conta(f, 'c'), [], ['SERVIÇO', 'ORDENS'], ...conta(f, 't')], [40, 26]);
  por('Ordens', [['O.S', 'CIDADE', 'SERVIÇO', 'INÍCIO', 'SITUAÇÃO'], ...f.map(x => [x.os, x.c, x.t, diaExcel(x.d), x.r ? 'Aceita com ressalva' : 'Bate'])], [11, 24, 36, 12, 20]);
  por('Ressalvas', [['O.S', 'CIDADE', 'SITUAÇÃO', 'DIFERENÇA', 'MOTIVO'], ...f.filter(x => x.r).map(x => [x.os, x.c, GRUPOS[x.g][0], x.m || '', x.r])], [11, 24, 26, 60, 40]);
  return wb;
}

/* ---------- janela ---------- */
export function telaMedicao(p) {
  const { ocupado, pronto, carregarXLSX, buscarNumeros, editar, podeEditar, onde, ler, dono, xl } = p;
  const refM = id => C.F.doc(C.db, 'medicoes', id), podeAprovar = () => dono() || EU.aprova;
  let cli = null, nossas = [], r = [], res = {}, g = '', lim = 200, salva = null, semRegra = false, comparada = '', mudou = false;
  const data = rot => { const i = h('input', { type: 'date' }); return { i, el: h('label', {}, rot, i) }; };
  const de = data('Encerradas de'), ate = data('Até'), arq = h('input', { type: 'file', accept: '.xlsx,.xls' });
  const info = h('p', { class: 'dica', style: 'margin:0' }), avisos = h('div', {}), grupos = h('div', { class: 'grupos' }), obra = h('p', { style: 'margin:0' }), cid = h('select', { 'aria-label': 'Cidade', onchange: () => { lim = 200; lista(); } }), bus = h('input', { placeholder: 'Buscar O.S', inputMode: 'numeric', 'aria-label': 'Buscar O.S', oninput: () => { lim = 200; lista(); } });
  const motivo = h('input', { placeholder: 'Motivo para todas as listadas', 'aria-label': 'Motivo para todas as listadas' }), corpo = h('tbody', {}), mais = h('div', {}), pe = h('div', { class: 'pe' }), antigas = h('select', { 'aria-label': 'Medições anteriores' });
  const falta = () => r.filter(x => RESOLVER.includes(x.g) && !res[x.os]), filtradas = () => r.filter(x => (!g || x.g === g) && (!cid.value || chave(x.c) === chave(cid.value)) && x.os.includes(bus.value.replace(/\D/g, '')));
  const lote = h('div', { class: 'linha lote' }, motivo, h('button', { class: 'btn2', type: 'button', onclick: () => {
    const m = motivo.value.trim(), l = filtradas().filter(x => RESOLVER.includes(x.g) && !res[x.os]); if (!m) { motivo.focus(); return aviso('Falta o motivo', 'Escreva o motivo da ressalva.'); }
    l.forEach(x => { res[x.os] = m; }); mudou = true; motivo.value = ''; tudo();
  } }, 'Aceitar todas com ressalva'));
  const partes = h('div', { class: 'med-corpo' });

  function acao(x) {
    if (!RESOLVER.includes(x.g)) return '';
    const corrige = x.o && podeEditar() ? h('button', { class: 'btn2', type: 'button', onclick: () => editar(x.o, nova => { nossas = nossas.filter(o => o.id !== x.o.id); if (nova) nossas.push(nova); delete res[x.os]; refazer(); }) }, 'Corrigir') : null;
    if (!podeAprovar()) return corrige ? h('div', { class: 'linha' }, corrige) : '';
    if (res[x.os]) return h('div', { class: 'linha' }, h('span', { class: 'mot' }, 'Motivo: ' + res[x.os]), h('button', { class: 'btn2', type: 'button', onclick: () => { delete res[x.os]; tudo(); } }, 'Desfazer'));
    const i = h('input', { placeholder: 'Motivo da ressalva', 'aria-label': `Motivo da O.S ${x.os}` });
    const ok = () => { if (!i.value.trim()) { i.focus(); return aviso('Falta o motivo', 'Escreva o motivo da ressalva.'); } res[x.os] = i.value.trim(); mudou = true; tudo(); };
    i.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); ok(); } });
    return h('div', { class: 'linha' }, corrige, i, h('button', { class: 'btn2', type: 'button', onclick: ok }, 'Aceitar'));
  }
  function lista() {
    const l = filtradas();
    corpo.replaceChildren(...(l.length ? l.slice(0, lim).map(x => { const a = res[x.os]; return h('tr', {}, h('td', { class: 'nq' }, h('b', {}, x.os)), h('td', {}, x.c), h('td', {}, x.t), h('td', { class: 'nq' }, br(x.d)), h('td', {}, h('span', { class: 'tag ' + (a ? 'aberto' : GRUPOS[x.g][1]) }, a ? 'Aceita com ressalva' : GRUPOS[x.g][0]), x.m ? h('div', { class: 'dif' }, x.m) : null), h('td', {}, acao(x))); }) : [h('tr', {}, h('td', { colSpan: 6, class: 'vazio' }, 'Nenhuma ordem neste filtro.'))]));
    mais.replaceChildren(...(l.length > lim ? [h('button', { class: 'btn2', type: 'button', onclick: () => { lim += 300; lista(); } }, `Mostrar mais (${num(l.length - lim)})`)] : []));
    lote.hidden = !podeAprovar() || !l.some(x => RESOLVER.includes(x.g) && !res[x.os]);
  }
  const bFechar = () => h('button', { class: 'btn2', type: 'button', onclick: fechar }, 'Fechar');
  function rodapeMed() {
    const n = falta().length;
    if (salva) return pe.replaceChildren(h('div', { class: 'est' }, h('b', {}, 'Medição aprovada, período fechado'), h('span', {}, `Por ${salva.aprovado_por} em ${quando(salva.aprovado_em)}`)), dono() ? bReabrir : '', bPdf, bXls, bFechar());
    if (!comparada) return pe.replaceChildren(h('div', { class: 'est' }, h('span', {}, 'Escolha a planilha do cliente e clique em Comparar.')), bFechar());
    pe.replaceChildren(h('div', { class: 'est' }, h('b', {}, n ? pl(n, 'ordem sem resolver', 'ordens sem resolver') : 'Tudo resolvido'), h('span', {}, semRegra ? 'Para aprovar, falta publicar a regra da medição no Firebase.' : !podeAprovar() ? 'Seu acesso pode comparar, mas não aprovar.' : n ? 'Corrija ou aceite cada uma com o motivo para liberar a aprovação.' : 'A medição pode ser aprovada.')), podeAprovar() ? bAprovar : '', bFechar());
    bAprovar.disabled = n > 0 || semRegra || !r.length;
  }
  function tudo() {
    grupos.replaceChildren(...[['', 'Todas'], ...Object.entries(GRUPOS).map(([k, v]) => [k, v[0]])].map(([k, t]) => h('button', { type: 'button', 'aria-pressed': String(g === k), onclick: () => { g = k; lim = 200; tudo(); } }, h('strong', {}, num(k ? r.filter(x => x.g === k).length : r.length)), h('span', {}, t))));
    preencherSelect(cid, [...new Set(r.map(x => x.c).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pt-BR')), 'Todas as cidades'); lista(); rodapeMed();
  }
  const refazer = () => { r = comparar(cli.ordens, nossas, de.i.value, ate.i.value); tudo(); };

  arq.addEventListener('change', async () => {
    if (!arq.files[0]) return;
    info.textContent = 'Lendo a planilha...'; cli = null;
    try {
      await carregarXLSX(); cli = lerCliente(XLSX.read(await arq.files[0].arrayBuffer(), { type: 'array' }), xl);
      const fins = cli.ordens.map(o => o.fim).filter(Boolean).sort(); if (fins.length) { de.i.value = fins[0]; ate.i.value = fins.at(-1); }
      info.textContent = `${pl(cli.ordens.length, 'ordem', 'ordens')} na planilha do cliente. O período foi preenchido pelos encerramentos: confira e clique em Comparar.`;
    } catch (e) { console.error(e); arq.value = ''; info.textContent = ''; aviso('Planilha não lida', e?.code === 'planilha' ? e.message : e?.code ? msgErro(e) : 'Não consegui abrir esta planilha.'); }
  });
  const bComparar = h('button', { class: 'btn', type: 'button', onclick: () => ocupado(bComparar, async () => {
    const a = de.i.value, b = ate.i.value;
    if (!cli) return aviso('Falta a planilha', 'Escolha a planilha de medição do cliente.');
    if (!a || !b || a > b) return aviso('Confira as datas', 'Preencha as duas datas, da mais antiga para a mais nova.');
    if (mudou && !await aviso('Comparar de novo', 'As ressalvas que você escreveu serão apagadas.', [['Comparar', true], ['Cancelar', false]])) return;
    if (!await pronto()) return;
    let ja = null; semRegra = false;
    try { const s = await C.F.getDocFromServer(refM(`${a}_${b}`)); ja = s.exists() ? s.data() : null; } catch (e) { if (e?.code !== 'permission-denied') throw e; semRegra = true; }
    if (ja?.status === 'aprovada') { abrirSalva(ja); return aviso('Período já aprovado', 'Esta medição já foi aprovada. Abri o relatório dela.'); }
    // Encerradas no período e, das que o cliente mediu, as que estiverem em qualquer outra data.
    const l = ler(await C.F.getDocsFromServer(onde(['termino', '>=', a], ['termino', '<=', b]))), tem = new Set(l.map(o => o.os));
    const resto = await buscarNumeros(cli.ordens.filter(o => !tem.has(o.os) && !EH_PLAN(o.os)));
    // As planejadas ficam em outro lugar. Sem a regra publicada, a medição das outras continua funcionando.
    let plan = []; try { plan = await planDaMedicao(a, b, cli.ordens.map(o => o.os)); } catch (e) { if (e?.code !== 'permission-denied') throw e; aviso('Planejadas fora da comparação', 'O Firebase não autorizou a leitura das planejadas. Confira se as regras novas (Versão 7) foram publicadas.'); }
    nossas = [...new Map([...l, ...resto, ...plan].map(o => [o.id, o])).values()];
    const np = plan.filter(o => o.termino >= a && o.termino <= b).length, cp = cli.ordens.filter(o => EH_PLAN(o.os)).length;
    res = {}; mudou = false; salva = null; g = ''; lim = 200; bus.value = ''; cid.value = ''; comparada = `${a}_${b}`;
    r = comparar(cli.ordens, nossas, a, b);
    // Medição reaberta: as ressalvas anteriores voltam para as ordens que ainda têm diferença.
    if (ja) for (const x of JSON.parse(ja.dados)) if (x.r && r.some(y => y.os === x.os && RESOLVER.includes(y.g))) res[x.os] = x.r;
    avisos.replaceChildren(...(cli.avisos.length ? [h('div', { class: 'av' }, h('b', {}, 'Avisos da planilha do cliente'), h('ul', {}, cli.avisos.map(t => h('li', {}, t))))] : []));
    obra.replaceChildren(...(cli.obra ? [h('b', {}, 'Acompanhamento de obras no cliente: '), `${pl(cli.obra.n, 'ordem', 'ordens')}, ${num(cli.obra.h)} horas, ${reais(cli.obra.v)}`] : []));
    info.textContent = `Nosso controle: ${pl(l.filter(fechada).length, 'ordem encerrada', 'ordens encerradas')}${np ? ` e ${pl(np, 'planejada', 'planejadas')}` : ''} no período. Cliente: ${pl(cli.ordens.length, 'ordem', 'ordens')}${cp ? `, sendo ${pl(cp, 'planejada', 'planejadas')}` : ''}.`;
    tela();
  }) }, 'Comparar');
  // Mudou a data depois de comparar: precisa comparar de novo antes de aprovar.
  for (const x of [de.i, ate.i, arq]) x.addEventListener('change', () => { if (comparada) { comparada = ''; r = []; res = {}; mudou = false; tela(); } });

  const bAprovar = h('button', { class: 'btn', type: 'button', onclick: () => ocupado(bAprovar, async () => {
    if (falta().length || !await pronto()) return;
    const l = r.filter(x => x.g === 'ok' || res[x.os]).map(x => ({ os: x.os, c: x.c, t: x.t, d: x.d, g: x.g, ...(x.m ? { m: x.m } : {}), ...(res[x.os] ? { r: res[x.os] } : {}) }));
    const [a, b] = comparada.split('_'), nr = l.filter(x => x.r).length;
    if (!l.length) return aviso('Nada para aprovar', 'Nenhuma ordem bateu nem foi aceita.');
    if (!await aviso('Aprovar medição', `Período: ${br(a)} a ${br(b)}\n${pl(l.length, 'ordem', 'ordens')}, ${num(nr)} com ressalva.\n\nDepois de aprovar, o período fica fechado e só o administrador pode reabrir.`, [['Aprovar', true], ['Cancelar', false]])) return;
    const m = { de: a, ate: b, status: 'aprovada', aprovado_por: EU.nome || '', aprovado_uid: EU.id, aprovado_em: new Date().toISOString(), total: l.length, ressalvas: nr, obra: cli.obra, dados: JSON.stringify(l) };
    try { await C.F.setDoc(refM(comparada), m); } catch (e) { return aviso('A medição não foi aprovada', e?.code === 'permission-denied' ? 'O Firebase não autorizou. Confira se a regra da medição foi publicada, se este acesso pode aprovar e se o período já não foi aprovado por outra pessoa.' : msgErro(e)); }
    mudou = false; abrirSalva(m); carregarAntigas();
  }) }, 'Aprovar medição');
  const bReabrir = h('button', { class: 'btn2', type: 'button', onclick: () => ocupado(bReabrir, async () => {
    if (!await pronto() || !await aviso('Reabrir período', 'A medição deixa de valer como aprovada até ser aprovada de novo. As ressalvas ficam guardadas.', [['Reabrir', true], ['Cancelar', false]])) return;
    await C.F.updateDoc(refM(`${salva.de}_${salva.ate}`), { status: 'reaberta', reaberto_por: EU.nome || '', reaberto_em: new Date().toISOString() });
    de.i.value = salva.de; ate.i.value = salva.ate; salva = null; comparada = ''; r = []; info.textContent = cli ? 'Período reaberto. Clique em Comparar.' : 'Período reaberto. Escolha a planilha do cliente e compare de novo.'; tela(); carregarAntigas();
  }) }, 'Reabrir período');
  const bPdf = h('button', { class: 'btn', type: 'button', onclick: () => ocupado(bPdf, async () => (await pdfMedicao(salva)).save(nomeArq(salva) + '.pdf')) }, 'Baixar PDF');
  const bXls = h('button', { class: 'btn2', type: 'button', onclick: () => ocupado(bXls, async () => { await carregarXLSX(); XLSX.writeFile(excelMedicao(salva), nomeArq(salva) + '.xlsx'); }) }, 'Baixar Excel');
  function abrirSalva(m) { salva = { ...m, lista: JSON.parse(m.dados) }; tela(); }

  const tab = (a, l) => h('table', {}, h('thead', {}, h('tr', {}, h('th', {}, a), h('th', {}, 'ORDENS'))), h('tbody', {}, l.map(([x, n]) => h('tr', {}, h('td', {}, x), h('td', {}, num(n))))));
  function tela() {
    if (salva) {
      const s = salva.lista.filter(x => x.r);
      partes.replaceChildren(h('section', { class: 'box rel-med' }, h('div', { class: 'cab' }, marca(), h('img', { src: LOGO, alt: 'Engemont' })), h('h2', {}, 'Relatório de medição'),
        h('p', {}, `Período: ${br(salva.de)} a ${br(salva.ate)}`), h('p', {}, `Aprovado por ${salva.aprovado_por} em ${quando(salva.aprovado_em)}`), h('p', {}, h('b', {}, pl(salva.lista.length, 'ordem aprovada', 'ordens aprovadas')), `, ${num(s.length)} com ressalva`),
        salva.obra ? h('p', {}, `Acompanhamento de obras no cliente: ${pl(salva.obra.n, 'ordem', 'ordens')}, ${num(salva.obra.h)} horas, ${reais(salva.obra.v)}`) : null,
        separado(salva.lista).length ? h('p', {}, separado(salva.lista).map(([a, n]) => `${a}: ${num(n)}`).join('   |   ')) : null,
        h('div', { class: 'duo' }, tab('CIDADE', conta(salva.lista, 'c')), tab('SERVIÇO', conta(salva.lista, 't'))),
        s.length ? h('table', { class: 'ress' }, h('thead', {}, h('tr', {}, ['O.S COM RESSALVA', 'SITUAÇÃO', 'MOTIVO'].map(x => h('th', {}, x)))), h('tbody', {}, s.slice(0, 300).map(x => h('tr', {}, h('td', {}, x.os), h('td', {}, GRUPOS[x.g][0]), h('td', {}, x.r))))) : null,
        h('p', { class: 'dica', style: 'margin:12px 0 0' }, 'A lista completa das ordens sai no PDF e no Excel.')),
        h('div', {}, h('button', { class: 'btn2', type: 'button', onclick: () => { salva = null; comparada = ''; r = []; antigas.value = ''; tela(); } }, 'Fazer outra comparação')));
      return rodapeMed();
    }
    partes.replaceChildren(h('section', { class: 'box fonte' }, h('label', { class: 'arq' }, 'Planilha de medição do cliente', arq), de.el, ate.el, bComparar, info),
      ...(comparada ? [avisos, grupos, obra, h('div', { class: 'linha fil' }, cid, bus, lote), h('div', { class: 'tabmed' }, h('table', {}, h('thead', {}, h('tr', {}, ['O.S', 'CIDADE', 'SERVIÇO', 'INÍCIO', 'RESULTADO', 'AÇÃO'].map(x => h('th', {}, x)))), corpo)), mais] : []));
    obra.hidden = !obra.childNodes.length;
    if (comparada) tudo(); else rodapeMed();
  }
  let feitas = [];
  async function carregarAntigas() {
    try { feitas = ler(await C.F.getDocs(C.F.query(C.F.collection(C.db, 'medicoes'), C.F.orderBy('aprovado_em', 'desc'), C.F.limit(24)))).filter(m => m.status === 'aprovada'); } catch (e) { console.error(e); if (e?.code === 'permission-denied') { semRegra = true; rodapeMed(); } }
    antigas.replaceChildren(h('option', { value: '' }, 'Medições aprovadas...'), ...feitas.map(m => h('option', { value: m.id }, `${br(m.de)} a ${br(m.ate)}`))); antigas.hidden = !feitas.length;
  }
  antigas.hidden = true;
  antigas.addEventListener('change', async () => {
    const m = feitas.find(x => x.id === antigas.value); if (!m) return;
    if (mudou && !await aviso('Abrir outra medição', 'As ressalvas que você escreveu serão apagadas.', [['Abrir', true], ['Cancelar', false]])) { antigas.value = ''; return; }
    mudou = false; comparada = ''; r = []; res = {}; abrirSalva(m);
  });
  async function fechar() { if (!mudou || await aviso('Fechar a medição', 'A medição ainda não foi aprovada. As ressalvas que você escreveu serão apagadas.', [['Fechar', true], ['Continuar aqui', false]])) d.close(); }
  const d = h('dialog', { class: 'medicao' }, h('div', { class: 'topo' }, marca(), h('h3', {}, 'Medição'), antigas), partes, pe);
  d.addEventListener('cancel', e => { e.preventDefault(); fechar(); }); d.addEventListener('close', () => d.remove());
  tela(); document.body.append(d); d.showModal(); carregarAntigas();
}
