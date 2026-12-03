/**
 * GESTÃO DE EVENTOS – Legacy School
 * Script vinculado à planilha mestre (Extensões > Apps Script). Gratuito.
 *
 * SEGURANÇA
 *  - A planilha fica PRIVADA; o painel lê por este script, com chave de acesso.
 *  - Duas chaves: GESTOR (lê tudo e conclui tarefas) e LEITOR (sem financeiro,
 *    fornecedores, equipes e custos). Ficam só nas "Propriedades do script".
 *  - Toda alteração feita pelo painel é gravada na aba "Log".
 *  - Chaves erradas são recusadas com atraso; trocar as chaves revoga o acesso.
 */
const TABS = ['Config','Eventos','Orcamento','Fornecedores','Equipes','Operacao','Resultados','Padrao','Briefing','Riscos','Andamento','Modelos','RunSheet','Itens','Links','Cotacoes'];
const OCULTAS_LEITOR = ['Orcamento','Fornecedores','Equipes','Resultados','Cotacoes'];
const P = () => PropertiesService.getScriptProperties();
const hoje0 = () => { const d = new Date(); d.setHours(12,0,0,0); return d; };

/* ===== MENU E CONFIGURAÇÃO ===== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Gestão de Eventos')
    .addItem('1. Configurar (executar uma vez)', 'configurar')
    .addItem('Mostrar chaves de acesso', 'mostrarAcessos')
    .addItem('Gerar novas chaves (revoga as antigas)', 'novasChaves')
    .addSeparator()
    .addItem('Pausar e-mails diários', 'pausarEmails')
    .addItem('Retomar e-mails diários', 'retomarEmails')
    .addItem('Ver situação dos e-mails', 'situacaoEmails')
    .addSeparator()
    .addItem('Enviar resumo agora (teste)', 'resumoDiario')
    .addItem('Sincronizar agenda agora', 'agendaEventos')
    .addItem('Fazer backup agora', 'backup')
    .addToUi();
}
function chave() { return Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,'').slice(0,12); }
function novasChaves() {
  P().setProperty('TOKEN_GESTOR', chave());
  P().setProperty('TOKEN_LEITOR', chave());
  log_('chaves renovadas', '', '', '');
  mostrarAcessos();
}
function configurar() {
  if (!P().getProperty('TOKEN_GESTOR')) P().setProperty('TOKEN_GESTOR', chave());
  if (!P().getProperty('TOKEN_LEITOR')) P().setProperty('TOKEN_LEITOR', chave());
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('resumoDiario').timeBased().atHour(7).everyDays(1).create();
  ScriptApp.newTrigger('agendaEventos').timeBased().atHour(6).everyDays(1).create();
  ScriptApp.newTrigger('backup').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(3).create();
  log_('configuração concluída', '', '', '');
  mostrarAcessos();
}
function mostrarAcessos() {
  SpreadsheetApp.getUi().alert('Chaves de acesso (não compartilhe em grupos públicos)',
    'GESTOR (você e quem coordena): ' + P().getProperty('TOKEN_GESTOR') +
    '\n\nLEITOR (equipe de apoio, sem dados financeiros): ' + P().getProperty('TOKEN_LEITOR') +
    '\n\nCole a chave no painel junto com o endereço do aplicativo da Web.', SpreadsheetApp.getUi().ButtonSet.OK);
}

/* ===== PAUSAR E RETOMAR OS E-MAILS DIÁRIOS ===== */
const pausado_ = () => P().getProperty('EMAIL_PAUSADO') === '1';
function setPausa_(v) { P().setProperty('EMAIL_PAUSADO', v ? '1' : '0'); log_(v ? 'e-mails diários pausados' : 'e-mails diários retomados', '', '', ''); return v; }
function pausarEmails() { setPausa_(true); SpreadsheetApp.getUi().alert('E-mails diários PAUSADOS', 'Nenhum resumo automático será enviado até você retomar (menu Gestão de Eventos > Retomar e-mails diários, ou botão no painel). O envio manual de teste continua disponível.', SpreadsheetApp.getUi().ButtonSet.OK); }
function retomarEmails() { setPausa_(false); SpreadsheetApp.getUi().alert('E-mails diários ATIVOS', 'O resumo volta a ser enviado todos os dias às 7h para: ' + destinatarios_().join(', '), SpreadsheetApp.getUi().ButtonSet.OK); }
function situacaoEmails() { SpreadsheetApp.getUi().alert('Situação dos e-mails diários', (pausado_() ? 'PAUSADOS' : 'ATIVOS (enviados às 7h)') + '\n\nDestinatários: ' + destinatarios_().join(', ') + '\n\nPara mudar os destinatários, edite a linha "emails_aviso" na aba Config.', SpreadsheetApp.getUi().ButtonSet.OK); }

/* ===== API DO PAINEL ===== */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const cb = String(p.cb || 'cb').replace(/[^\w.]/g, '').slice(0, 40);
  let out;
  try {
    const papel = papel_(p.t);
    if (!papel) { Utilities.sleep(1500); throw new Error('acesso negado'); }
    if (p.a === 'pausa') {
      if (papel !== 'gestor') throw new Error('sem permissão para alterar');
      out = { ok: true, pausado: setPausa_(String(p.st) === '1') };
    } else if (p.a === 'done') {
      if (papel !== 'gestor') throw new Error('sem permissão para alterar');
      out = { ok: marcar_(String(p.ev || ''), String(p.item || ''), String(p.st || 'Concluída')) };
    } else {
      out = { role: papel, dados: ler_(papel), pausado: pausado_() };
    }
  } catch (err) { out = { erro: String(err.message || err) }; }
  return ContentService.createTextOutput(cb + '(' + JSON.stringify(out) + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
}
function papel_(t) {
  if (!t || t.length < 20) return null;
  if (t === P().getProperty('TOKEN_GESTOR')) return 'gestor';
  if (t === P().getProperty('TOKEN_LEITOR')) return 'leitor';
  return null;
}
function ler_(papel) {
  const ss = SpreadsheetApp.getActive(), o = {};
  TABS.forEach(n => {
    if (papel === 'leitor' && OCULTAS_LEITOR.indexOf(n) >= 0) { o[n] = []; return; }
    const sh = ss.getSheetByName(n);
    o[n] = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getDisplayValues() : [];
    if (papel === 'leitor' && n === 'Itens') o[n].forEach(r => { r[4] = ''; }); // sem valores unitários
  });
  return o;
}
function marcar_(ev, item, st) {
  if (!ev || !item || ev.length > 200 || item.length > 300) throw new Error('dados inválidos');
  if (['Pendente','Em andamento','Concluída','Bloqueada'].indexOf(st) < 0) throw new Error('status inválido');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName('Andamento'), norm = s => String(s).trim().toLowerCase();
    const v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
    let linha = 0;
    for (let i = 0; i < v.length; i++) if (norm(v[i][0]) === norm(ev) && norm(v[i][1]) === norm(item)) { linha = i + 2; break; }
    const nota = 'Atualizado pelo painel em ' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');
    if (linha) { sh.getRange(linha, 3).setValue(st); sh.getRange(linha, 4).setValue(nota); }
    else sh.appendRow([ev, item, st, nota]);
    log_('marcar', ev, item, st);
    return true;
  } finally { lock.releaseLock(); }
}
function log_(acao, ev, item, st) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Log') || ss.insertSheet('Log');
  if (sh.getLastRow() === 0) sh.appendRow(['Quando', 'Ação', 'Evento', 'Item', 'Status']);
  sh.appendRow([new Date(), acao, ev, item, st]);
}

/* ===== LEITURA DE DATAS ===== */
function dia_(v) {
  if (v instanceof Date) { const d = new Date(v); d.setHours(12,0,0,0); return d; }
  const m = String(v || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1], 12);
  const i = String(v || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  return i ? new Date(+i[1], +i[2] - 1, +i[3], 12) : null;
}
const fmt_ = d => Utilities.formatDate(d, 'America/Sao_Paulo', 'dd/MM/yyyy');
const nm_ = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
function tabela_(n) { const sh = SpreadsheetApp.getActive().getSheetByName(n); return sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues() : []; }
function destinatarios_() {
  const e = new Set([Session.getEffectiveUser().getEmail()]);
  tabela_('Config').forEach(r => { if (nm_(r[0]) === 'emails_aviso') String(r[1]).split(/[,;\s]+/).forEach(x => x.indexOf('@') > 0 && e.add(x)); });
  return Array.from(e);
}

/* ===== RESUMO DIÁRIO POR E-MAIL ===== */
function resumoDiario(e) {
  if (e && e.triggerUid && pausado_()) return; // disparo automático respeita a pausa; o teste manual sempre envia
  const h = hoje0(), eventos = tabela_('Eventos').filter(r => { const d = dia_(r[1]); return r[0] && d && d >= h; }).sort((a, b) => dia_(a[1]) - dia_(b[1]));
  if (!eventos.length) return;
  const padrao = tabela_('Padrao'), and = tabela_('Andamento'), linhas = [];
  eventos.slice(0, 5).forEach(r => {
    const nome = r[0], data = dia_(r[1]), dias = Math.round((data - h) / 864e5), tipo = nm_(r[3]);
    const feitas = and.filter(a => nm_(a[0]) === nm_(nome) && nm_(a[2]).indexOf('conclu') === 0).map(a => nm_(a[1]));
    const A = [], H = [], W = [];
    padrao.forEach(p => {
      if (!p[1] || (p[4] && tipo.indexOf(nm_(p[4])) < 0) || feitas.indexOf(nm_(p[1])) >= 0) return;
      const prazo = new Date(data); prazo.setDate(prazo.getDate() - Number(p[2] || 0));
      const f = Math.round((prazo - h) / 864e5), t = p[1] + ' (' + fmt_(prazo) + ')';
      if (f < 0) A.push(t); else if (f === 0) H.push(t); else if (f <= 7) W.push(t);
    });
    linhas.push('■ ' + nome + ' — ' + (dias === 0 ? 'HOJE' : 'faltam ' + dias + ' dia(s)') + ' (' + fmt_(data) + ')');
    if (A.length) linhas.push('  ATRASADAS:\n   - ' + A.join('\n   - '));
    if (H.length) linhas.push('  PARA HOJE:\n   - ' + H.join('\n   - '));
    if (W.length) linhas.push('  NOS PRÓXIMOS 7 DIAS:\n   - ' + W.join('\n   - '));
    if (!A.length && !H.length && !W.length) linhas.push('  Nada pendente nesta semana.');
    linhas.push('');
  });
  const lim = new Date(h); lim.setDate(lim.getDate() + 30);
  const venc = tabela_('Fornecedores').filter(r => { const d = dia_(r[3]); return r[0] && d && d <= lim && nm_(r[5]) === 'contratado'; }).map(r => r[0] + ' — contrato vence em ' + fmt_(dia_(r[3])));
  if (venc.length) linhas.push('CONTRATOS A VENCER (30 dias):\n - ' + venc.join('\n - '), '');
  const atras = tabela_('Itens').filter(r => { const st = nm_(r[6]); if (/^(entregue|conferido|distribuido)/.test(st)) return false; const a = dia_(r[7]), b = dia_(r[8]); return (a && a < h) || (b && b < h); }).map(r => r[1] + ' (' + r[0] + ') — ' + r[6]);
  if (atras.length) linhas.push('MATERIAIS E BRINDES ATRASADOS:\n - ' + atras.join('\n - '), '');
  const semPlanoB = tabela_('Riscos').filter(r => Number(r[2]) * Number(r[3]) >= 6 && !r[5]).length;
  if (semPlanoB) linhas.push('Riscos altos sem Plano B: ' + semPlanoB, '');
  MailApp.sendEmail({ to: destinatarios_().join(','), subject: 'Gestão de Eventos — o que fazer hoje (' + fmt_(h) + ')', body: linhas.join('\n') + '\nAbra o painel para o guia completo.\nPara pausar estes e-mails: painel > Guia > Avisos > Pausar, ou menu Gestão de Eventos na planilha.' });
}

/* ===== AGENDA GOOGLE ===== */
function agendaEventos() {
  const cal = CalendarApp.getDefaultCalendar(), h = hoje0();
  tabela_('Eventos').forEach(r => {
    const d = dia_(r[1]); if (!r[0] || !d || d < h) return;
    [[0, ''], [7, 'D-7: '], [1, 'D-1: ']].forEach(([antes, pref]) => {
      const dia = new Date(d); dia.setDate(dia.getDate() - antes); if (dia < h) return;
      const titulo = '[Evento] ' + pref + r[0];
      if (cal.getEventsForDay(dia).some(ev => ev.getTitle() === titulo)) return;
      const ev = cal.createAllDayEvent(titulo, dia, { description: 'Criado pela Gestão de Eventos. Local: ' + (r[2] || '—') });
      ev.addPopupReminder(antes === 0 ? 60 : 24 * 60);
    });
  });
}

/* ===== BACKUP SEMANAL (cópia privada no seu Drive) ===== */
function backup() {
  const arq = DriveApp.getFileById(SpreadsheetApp.getActive().getId()), nome = 'Backups – Gestão de Eventos';
  const it = DriveApp.getFoldersByName(nome), pasta = it.hasNext() ? it.next() : DriveApp.createFolder(nome);
  arq.makeCopy(arq.getName() + ' — backup ' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd'), pasta);
  const copias = []; const fs = pasta.getFiles(); while (fs.hasNext()) copias.push(fs.next());
  copias.sort((a, b) => b.getDateCreated() - a.getDateCreated()).slice(8).forEach(f => f.setTrashed(true));
}
