/* ROBÔ DE ALERTAS - cole este código em script.google.com e execute a função "instalar".
   Ele roda nos servidores do Google a cada 15 minutos, mesmo com o computador e o celular desligados.
   Não compartilhe este código: ele contém o acesso do robô. */

// Preencha só quando tiver a API oficial do WhatsApp (Meta). Enquanto estiver vazio, o robô envia só e-mail.
const WHATSAPP_TOKEN = '';
const WHATSAPP_ID_DO_NUMERO = '';
const WHATSAPP_MODELO = 'alerta_ordens';

const PROJETO = '@@PROJETO@@';
const CHAVE = '@@CHAVE@@';
const ROBO_EMAIL = '@@EMAIL@@';
const ROBO_SENHA = '@@SENHA@@';
const LINK = '@@LINK@@';
const FUSO = 'America/Sao_Paulo';

function instalar() {
  const s = entrar_();
  const d = ler_(s, 'config/destinos');
  if (!d) throw new Error('Abra o sistema no computador, clique em "Alertas", cadastre os destinatários e salve. Depois execute de novo.');
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('verificar').timeBased().everyMinutes(15).create();
  PropertiesService.getScriptProperties().setProperty('teste', String(d.teste_em || ''));
  const r = enviar_(d, 'Teste do robô de alertas', [], true);
  situacao_(s, r.erros);
  console.log('Robô instalado. Envios feitos: ' + r.ok + (r.erros.length ? '. Problemas: ' + r.erros.join(' | ') : '. Nenhum problema.'));
}

function verificar() {
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(5000)) return;
  try { verificar_(); } finally { trava.releaseLock(); }
}

function verificar_() {
  const P = PropertiesService.getScriptProperties(), s = entrar_(), erros = [];
  const d = ler_(s, 'config/destinos') || {};
  const c = Object.assign({ horas_ativo: true, horas: 6, diario_ativo: true, diario_hora: '16:00', dias: [0, 1, 2, 3, 4, 5, 6] }, ler_(s, 'config/alertas') || {});
  const agora = new Date(), [hoje, hora, sem] = Utilities.formatDate(agora, FUSO, 'yyyy-MM-dd HH:mm u').split(' ');
  if (d.teste_em && String(d.teste_em) !== P.getProperty('teste')) {
    erros.push(...enviar_(d, 'Teste do robô de alertas', [], true).erros);
    P.setProperty('teste', String(d.teste_em));
  }
  const pend = pendentes_(s), incluidas = {};
  // Aviso geral do dia.
  const marca = hoje + ' ' + c.diario_hora;
  if (c.diario_ativo && hora >= c.diario_hora && c.dias.indexOf(Number(sem) % 7) >= 0 && P.getProperty('diario') !== marca) {
    const l = pend.filter(o => o.inicio && o.inicio <= hoje);
    const r = l.length ? enviar_(d, 'Aviso das ' + c.diario_hora + ': ' + l.length + (l.length === 1 ? ' ordem' : ' ordens') + ' sem encerramento', l) : { ok: 1, erros: [] };
    erros.push(...r.erros);
    if (r.ok) { P.setProperty('diario', marca); l.forEach(o => { incluidas[o.id] = 1; }); }
  }
  // Ordens que passaram do prazo em horas desde o lançamento. Cada uma é avisada uma vez só.
  const jaFoi = {};
  for (let i = 0, t; (t = P.getProperty('avisadas' + i)); i++) t.split(',').forEach(x => { jaFoi[x] = 1; });
  const vencidas = c.horas_ativo ? pend.filter(o => o.criado_em && agora - new Date(o.criado_em) >= c.horas * 3600000) : [];
  const novas = vencidas.filter(o => !jaFoi[o.id] && !incluidas[o.id]);
  let deuCerto = true;
  if (novas.length) {
    const r = enviar_(d, novas.length + (novas.length === 1 ? ' ordem passou' : ' ordens passaram') + ' de ' + c.horas + 'h sem encerramento', novas);
    erros.push(...r.erros); deuCerto = r.ok > 0;
  }
  const ids = vencidas.map(o => o.id).filter(x => jaFoi[x] || incluidas[x] || deuCerto);
  Object.keys(P.getProperties()).filter(k => /^avisadas/.test(k)).forEach(k => P.deleteProperty(k));
  for (let i = 0; i * 300 < ids.length; i++) P.setProperty('avisadas' + i, ids.slice(i * 300, i * 300 + 300).join(','));
  situacao_(s, erros);
}

/* ---------- envio ---------- */
function enviar_(d, titulo, lista, teste) {
  const r = { ok: 0, erros: [] }, esc = t => String(t || '').replace(/[&<>"]/g, x => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[x]);
  const br = t => t ? t.split('-').reverse().join('/') : '';
  const tentar = (quem, fn) => { try { fn(); r.ok++; } catch (e) { r.erros.push(quem + ': ' + String(e.message || e).slice(0, 180)); } };
  const emails = d.email_ativo ? (d.emails || []).filter(x => x.ativo) : [], numeros = d.zap_ativo ? (d.numeros || []).filter(x => x.ativo) : [];
  if (!emails.length && !numeros.length) { r.erros.push('Nenhum e-mail ou número ativo para receber alertas.'); return r; }
  const html = '<div style="font-family:Arial,sans-serif;color:#1F2937"><h2 style="color:#B91C1C;margin:0 0 12px">' + esc(titulo) + '</h2>' + (teste ? '<p>Se você recebeu este e-mail, os alertas estão funcionando.</p>' :
    '<table cellpadding="7" style="border-collapse:collapse;font-size:14px"><tr style="background:#F3F4F6;text-align:left"><th>O.S</th><th>Nota</th><th>Cidade</th><th>Tipo</th><th>Início</th><th>Técnico</th></tr>' +
    lista.slice(0, 200).map(o => '<tr style="border-bottom:1px solid #E5E7EB"><td><b>' + [o.os, o.nota, o.cidade, o.tipo, br(o.inicio), o.tecnico].map(esc).join('</td><td>').replace('</td>', '</b></td>') + '</td></tr>').join('') + '</table>' + (lista.length > 200 ? '<p>E mais ' + (lista.length - 200) + '.</p>' : '')) +
    '<p><a href="' + LINK + '">Abrir a consulta de ordens</a></p></div>';
  const texto = teste ? 'Se você recebeu este e-mail, os alertas estão funcionando.' : lista.map(o => [o.os || o.nota, o.cidade, o.tipo].join(' - ')).join('\n');
  emails.forEach(x => tentar(x.email, () => MailApp.sendEmail({ to: x.email, subject: '[OS Control - PRO] ' + titulo, body: texto + '\n\n' + LINK, htmlBody: html, name: 'OS Control - PRO' })));
  if (numeros.length && (!WHATSAPP_TOKEN || !WHATSAPP_ID_DO_NUMERO)) r.erros.push('WhatsApp automático: falta configurar a API oficial da Meta no código do robô.');
  else numeros.forEach(x => tentar('WhatsApp ' + x.numero, () => {
    const resumo = teste ? 'teste' : lista.slice(0, 15).map(o => (o.os || o.nota) + ' ' + (o.cidade || '')).join('; ') + (lista.length > 15 ? '; e mais ' + (lista.length - 15) : '');
    const p = [titulo, String(lista.length), resumo].map(t => ({ type: 'text', text: String(t).replace(/\s+/g, ' ').slice(0, 600) }));
    const resp = UrlFetchApp.fetch('https://graph.facebook.com/v24.0/' + WHATSAPP_ID_DO_NUMERO + '/messages', { method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + WHATSAPP_TOKEN }, muteHttpExceptions: true,
      payload: JSON.stringify({ messaging_product: 'whatsapp', to: x.numero, type: 'template', template: { name: WHATSAPP_MODELO, language: { code: 'pt_BR' }, components: [{ type: 'body', parameters: p }] } }) });
    if (resp.getResponseCode() >= 300) throw new Error(((JSON.parse(resp.getContentText() || '{}').error) || {}).message || 'erro ' + resp.getResponseCode());
  }));
  return r;
}

/* ---------- Firebase ---------- */
const BASE_ = 'https://firestore.googleapis.com/v1/projects/' + PROJETO + '/databases/(default)/documents';
function pedir_(url, op) {
  const r = UrlFetchApp.fetch(url, Object.assign({ muteHttpExceptions: true, contentType: 'application/json' }, op));
  const t = r.getContentText(), cod = r.getResponseCode();
  if (cod === 404) return null;
  if (cod >= 300) throw new Error('Firebase respondeu ' + cod + ': ' + t.slice(0, 250));
  return JSON.parse(t);
}
function entrar_() {
  return { Authorization: 'Bearer ' + pedir_('https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=' + CHAVE, { method: 'post', payload: JSON.stringify({ email: ROBO_EMAIL, password: ROBO_SENHA, returnSecureToken: true }) }).idToken };
}
function valor_(v) {
  if ('stringValue' in v) return v.stringValue;
  if ('integerValue' in v) return Number(v.integerValue);
  if ('doubleValue' in v) return v.doubleValue;
  if ('booleanValue' in v) return v.booleanValue;
  if ('arrayValue' in v) return (v.arrayValue.values || []).map(valor_);
  if ('mapValue' in v) return campos_(v.mapValue.fields);
  return null;
}
function campos_(f) { const o = {}; Object.keys(f || {}).forEach(k => { o[k] = valor_(f[k]); }); return o; }
function ler_(s, caminho) { const d = pedir_(BASE_ + '/' + caminho, { headers: s }); return d ? campos_(d.fields) : null; }
function pendentes_(s) {
  const r = pedir_(BASE_ + ':runQuery', { method: 'post', headers: s, payload: JSON.stringify({ structuredQuery: { from: [{ collectionId: 'ordens' }], where: { fieldFilter: { field: { fieldPath: 'executado' }, op: 'EQUAL', value: { stringValue: '' } } } } }) });
  return (r || []).filter(x => x.document).map(x => Object.assign({ id: x.document.name.split('/').pop() }, campos_(x.document.fields))).filter(o => !(o.termino && o.hora_termino)).sort((a, b) => String(a.inicio || '9').localeCompare(String(b.inicio || '9')));
}
function situacao_(s, erros) {
  pedir_(BASE_ + '/config/robo', { method: 'patch', headers: s, payload: JSON.stringify({ fields: { ultima: { stringValue: new Date().toISOString() }, erros: { arrayValue: { values: erros.slice(0, 10).map(e => ({ stringValue: e })) } } } }) });
}
