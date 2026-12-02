/**
 * AGENDA ONLINE + PAINEL – Rayles Medeiros Fisioterapia
 * Cole este código em: Planilha Google > Extensões > Apps Script.
 * 1) Rode a função "configurar" uma vez.
 * 2) Escreva sua senha do painel em SENHA_NOVA (logo abaixo), rode "definirSenha",
 *    depois APAGUE a senha (deixe só '') e salve.
 * 3) Publique como "App da Web" (Executar como: Eu · Quem pode acessar: Qualquer pessoa).
 */

const SENHA_NOVA = '';   // <- escreva a senha aqui só na hora de rodar "definirSenha"; depois apague

const CONFIRMAR_AUTOMATICO = true;  // true = o agendamento já entra como "Confirmado" (sem WhatsApp)
const AVISAR_POR_EMAIL = true;      // manda um e-mail a cada agendamento novo ou cancelado
const EMAIL_AVISO = '';             // vazio = o e-mail da conta dona da planilha; ou escreva outro
const LINK_PAINEL = 'https://rayles-medeiros.github.io/painel.html';
// Aviso também no WhatsApp da Rayles (serviço gratuito CallMeBot, opcional).
// Para ativar: veja o LEIA-ME, pegue a "apikey" e preencha as duas linhas abaixo.
const WHATSAPP_AVISO_TELEFONE = '';   // ex.: '+5588921535990'
const WHATSAPP_AVISO_APIKEY = '';     // ex.: '123456'

const ABA_AGENDA = 'Agendamentos';
const ABA_BLOQUEIOS = 'Bloqueios';
const ABA_CIDADES = 'Cidades';
const CAB_CIDADES = ['Data (ex.: 10/12/2026)', 'Cidade (igual ao app)', 'Início (ex.: 08:00)', 'Fim (ex.: 17:00)'];
const CABECALHO = ['Criado em', 'Data', 'Hora', 'Tratamento', 'Local', 'Nome', 'WhatsApp',
  'Primeira consulta', 'Pagamento', 'Queixa', 'Status', 'ID', 'Duração (min)'];
const COL = { data: 1, hora: 2, nome: 5, tel: 6, status: 10, id: 11, dur: 12 }; // índices (base 0)
const DURACAO_PADRAO = 60;   // usada em reservas antigas sem duração
const INTERVALO = 30;        // um bloqueio com hora fecha este tanto de minutos

/** Rode esta função uma vez para criar as abas. */
function configurar() {
  aba_(ABA_AGENDA, CABECALHO);
  aba_(ABA_BLOQUEIOS, ['Data (ex.: 25/12/2026)', 'Hora (opcional, ex.: 14:00)', 'Motivo']);
  aba_(ABA_CIDADES, CAB_CIDADES);
  aba_(ABA_PAC, CAB_PAC);
  aba_(ABA_SES, CAB_SES);
}

/** Consulta: devolve só os horários ocupados (sem dados pessoais) e os bloqueios. */
function doGet(e) {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const linhas = aba_(ABA_AGENDA, CABECALHO).getDataRange().getDisplayValues().slice(1);
  const ocupados = linhas
    .filter(r => r[COL.id] && !cancelado_(r[COL.status]) && data_(r[COL.data]) >= hoje)
    .map(r => data_(r[COL.data]) + ' ' + hora_(r[COL.hora]) + '|' + (Number(r[COL.dur]) || DURACAO_PADRAO));
  const bloqueios = lerBloqueios_();
  const ids = String((e && e.parameter && e.parameter.ids) || '').split(',').filter(String);
  const status = {};
  if (ids.length) linhas.forEach(r => { if (ids.indexOf(r[COL.id]) >= 0) status[r[COL.id]] = r[COL.status]; });
  const cidades = aba_(ABA_CIDADES, CAB_CIDADES).getDataRange().getDisplayValues().slice(1)
    .filter(r => r[0] && r[1] && data_(r[0]) >= hoje)
    .map(r => ({ data: data_(r[0]), cidade: String(r[1]).trim(), ini: r[2] ? hora_(r[2]) : '08:00', fim: r[3] ? hora_(r[3]) : '22:00' }));
  return json_({ ok: true, ocupados: ocupados, bloqueios: bloqueios, cidades: cidades, status: status });
}

/** Reserva ou cancelamento. Usa trava para dois pacientes não pegarem o mesmo horário. */
function doPost(e) {
  const trava = LockService.getScriptLock();
  trava.waitLock(20000);
  let aviso = null;
  try {
    const d = JSON.parse(e.postData.contents);
    if (String(d.acao || '').indexOf('adm_') === 0) return admin_(d);
    const aba = aba_(ABA_AGENDA, CABECALHO);
    const linhas = aba.getDataRange().getDisplayValues();

    if (d.acao === 'cancelar') {
      for (let i = 1; i < linhas.length; i++) {
        if (linhas[i][COL.id] === d.id && digitos_(linhas[i][COL.tel]) === digitos_(d.tel)) {
          aba.getRange(i + 1, COL.status + 1).setValue('Cancelado');
          const r = linhas[i];
          aviso = ['Cancelado: ' + r[COL.nome] + ' – ' + br_(data_(r[COL.data])) + ' às ' + hora_(r[COL.hora]),
            ['O paciente cancelou pelo app. O horário já voltou a ficar livre no site.', '',
             'Paciente: ' + r[COL.nome], 'WhatsApp: ' + r[COL.tel] + '  (https://wa.me/55' + digitos_(r[COL.tel]).replace(/^55/, '') + ')',
             'Atendimento: ' + r[3], 'Dia: ' + diaSemana_(data_(r[COL.data])) + ', ' + br_(data_(r[COL.data])) + ' às ' + hora_(r[COL.hora]),
             'Local: ' + r[4], '', 'Painel: ' + LINK_PAINEL],
            '❌ Cancelado pelo paciente: ' + r[COL.nome] + ' – ' + r[3] + ' – ' + diaSemana_(data_(r[COL.data])) + ', ' + br_(data_(r[COL.data])) + ' às ' + hora_(r[COL.hora]) + '. O horário voltou a ficar livre.'];
          return json_({ ok: true });
        }
      }
      return json_({ ok: false, motivo: 'nao_encontrado' });
    }

    const data = data_(d.data), hora = hora_(d.hora), dur = Math.max(15, Math.min(240, Number(d.dur) || DURACAO_PADRAO));
    if (!/^\d{4}-\d{2}-\d{2}$/.test(data) || !/^\d{2}:\d{2}$/.test(hora) || !d.id) {
      return json_({ ok: false, motivo: 'invalido' });
    }
    const ini = min_(hora), fim = ini + dur;
    const ocupado = linhas.slice(1).some(r => {
      if (!r[COL.id] || cancelado_(r[COL.status]) || data_(r[COL.data]) !== data) return false;
      const oi = min_(hora_(r[COL.hora])), of = oi + (Number(r[COL.dur]) || DURACAO_PADRAO);
      return ini < of && fim > oi;   // os horários se sobrepõem
    });
    const bloqueado = lerBloqueios_().some(b => b.data === data &&
      (!b.hora || (ini < min_(b.hora) + INTERVALO && fim > min_(b.hora))));
    if (ocupado || bloqueado) return json_({ ok: false, motivo: 'ocupado' });

    const status = CONFIRMAR_AUTOMATICO ? 'Confirmado' : 'Aguardando';
    aba.appendRow([new Date(), "'" + data, "'" + hora, txt_(d.servico), txt_(d.local), txt_(d.nome),
      txt_(d.tel), txt_(d.primeira), txt_(d.pagamento), txt_(d.queixa), status, txt_(d.id), dur]);
    aviso = ['Novo agendamento: ' + String(d.nome).slice(0, 60) + ' – ' + br_(data) + ' às ' + hora,
      ['Paciente: ' + d.nome, 'WhatsApp: ' + d.tel + '  (https://wa.me/55' + digitos_(d.tel).replace(/^55/, '') + ')', '',
       'Atendimento: ' + d.servico + ' (' + dur + ' min)', 'Dia: ' + diaSemana_(data) + ', ' + br_(data) + ' às ' + hora,
       'Local: ' + d.local, 'Primeira consulta: ' + (d.primeira || '-'), 'Pagamento: ' + (d.pagamento || '-'),
       'Queixa: ' + (d.queixa || '-'), '', 'Situação: ' + status, 'Painel: ' + LINK_PAINEL],
      '📅 Novo agendamento: ' + String(d.nome).slice(0, 60) + ' – ' + d.servico + ' – ' + diaSemana_(data) + ', ' + br_(data) + ' às ' + hora +
      ' (' + String(d.local).slice(0, 60) + '). WhatsApp do paciente: https://wa.me/55' + digitos_(d.tel).replace(/^55/, '') + ' · Painel: ' + LINK_PAINEL];
    return json_({ ok: true, status: status });
  } catch (err) {
    return json_({ ok: false, motivo: 'erro', detalhe: String(err) });
  } finally {
    trava.releaseLock();
    if (aviso) { avisar_(aviso[0], aviso[1]); if (aviso[2]) avisarWhatsApp_(aviso[2]); }
  }
}

/** Envia o aviso por e-mail (se falhar, o agendamento continua valendo). */
function avisar_(assunto, linhas) {
  if (!AVISAR_POR_EMAIL) return;
  try {
    const para = EMAIL_AVISO || Session.getEffectiveUser().getEmail();
    if (para) MailApp.sendEmail({ to: para, subject: assunto, body: linhas.join('\n'), name: 'Agenda Rayles' });
  } catch (err) { console.log('Aviso não enviado: ' + err); }
}

/** Mensagem curta no WhatsApp da Rayles (só nome, atendimento, dia e hora; sem a queixa). */
function avisarWhatsApp_(texto) {
  if (!WHATSAPP_AVISO_TELEFONE || !WHATSAPP_AVISO_APIKEY) return;
  try {
    UrlFetchApp.fetch('https://api.callmebot.com/whatsapp.php?phone=' + encodeURIComponent(WHATSAPP_AVISO_TELEFONE) +
      '&apikey=' + encodeURIComponent(WHATSAPP_AVISO_APIKEY) + '&text=' + encodeURIComponent(texto), { muteHttpExceptions: true });
  } catch (err) { console.log('WhatsApp não enviado: ' + err); }
}

/** Rode para testar o aviso no WhatsApp. */
function testarWhatsApp() {
  if (!WHATSAPP_AVISO_TELEFONE || !WHATSAPP_AVISO_APIKEY) throw new Error('Preencha WHATSAPP_AVISO_TELEFONE e WHATSAPP_AVISO_APIKEY primeiro.');
  avisarWhatsApp_('Teste: os avisos de agendamento no WhatsApp estão funcionando. Painel: ' + LINK_PAINEL);
  Logger.log('Mensagem de teste enviada. Confira o WhatsApp.');
}

/** Rode para testar se o e-mail de aviso está chegando. */
function testarAviso() {
  avisar_('Teste: aviso de agendamento', ['Se você recebeu este e-mail, os avisos de agendamento estão funcionando.', '', 'Painel: ' + LINK_PAINEL]);
  Logger.log('E-mail de teste enviado para ' + (EMAIL_AVISO || Session.getEffectiveUser().getEmail()));
}
function diaSemana_(iso) {
  const p = iso.split('-').map(Number);
  return ['domingo', 'segunda', 'terça', 'quarta', 'quinta', 'sexta', 'sábado'][new Date(p[0], p[1] - 1, p[2]).getDay()];
}

/* ================= PAINEL (área restrita da Rayles) ================= */
const ABA_PAC = 'Pacientes', ABA_SES = 'Sessões';
const CAB_PAC = ['ID', 'Criado em', 'Atualizado em', 'Nome', 'Telefone'];
const CAB_SES = ['ID', 'Paciente ID', 'Paciente', 'Data', 'Hora', 'Atendimento'];
const TABELAS = { pacientes: [ABA_PAC, CAB_PAC], sessoes: [ABA_SES, CAB_SES] };
const VALIDADE_DIAS = 30;      // o login no celular vale por 30 dias
const MAX_TENTATIVAS = 8;      // senha errada 8 vezes = painel trancado por 15 minutos

/** Grava a senha do painel (guardada só como "hash" nas propriedades do script). */
function definirSenha() {
  const s = String(SENHA_NOVA || '');
  if (s.length < 6) throw new Error('Escreva uma senha de pelo menos 6 caracteres entre as aspas de SENHA_NOVA e rode de novo.');
  const p = PropertiesService.getScriptProperties();
  const sal = Utilities.getUuid();
  p.setProperty('senha_sal', sal);
  p.setProperty('senha_hash', hash_(sal + s));
  sairTodos_();
  Logger.log('Senha definida! Agora APAGUE a senha de SENHA_NOVA (deixe só as aspas) e salve.');
}

/** Desconecta todos os aparelhos que entraram no painel. */
function sairDeTodosOsAparelhos() { sairTodos_(); Logger.log('Todos os aparelhos foram desconectados.'); }

function admin_(d) {
  const p = PropertiesService.getScriptProperties();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();

  if (d.acao === 'adm_login') {
    const cache = CacheService.getScriptCache();
    const falhas = Number(cache.get('falhas') || 0);
    if (falhas >= MAX_TENTATIVAS) return json_({ ok: false, motivo: 'bloqueado' });
    const sal = p.getProperty('senha_sal');
    if (!sal) return json_({ ok: false, motivo: 'sem_senha' });
    if (hash_(sal + String(d.senha || '')) !== p.getProperty('senha_hash')) {
      cache.put('falhas', String(falhas + 1), 900);
      Utilities.sleep(700);
      return json_({ ok: false, motivo: 'senha' });
    }
    cache.remove('falhas');
    const agora = Date.now(), props = p.getProperties();
    Object.keys(props).forEach(k => { if (k.indexOf('tk_') === 0 && Number(props[k]) < agora) p.deleteProperty(k); });
    const tk = Utilities.getUuid() + Utilities.getUuid();
    p.setProperty('tk_' + hash_(tk), String(agora + VALIDADE_DIAS * 864e5));
    return json_({ ok: true, token: tk });
  }

  const chave = 'tk_' + hash_(String(d.token || ''));
  if (!d.token || Number(p.getProperty(chave) || 0) < Date.now()) return json_({ ok: false, motivo: 'sessao' });

  switch (d.acao) {
    case 'adm_sair':
      p.deleteProperty(chave);
      return json_({ ok: true });

    case 'adm_senha': {
      const sal = p.getProperty('senha_sal');
      if (hash_(sal + String(d.atual || '')) !== p.getProperty('senha_hash')) return json_({ ok: false, motivo: 'senha' });
      if (String(d.nova || '').length < 6) return json_({ ok: false, motivo: 'curta' });
      const novoSal = Utilities.getUuid();
      p.setProperty('senha_sal', novoSal);
      p.setProperty('senha_hash', hash_(novoSal + String(d.nova)));
      sairTodos_();
      return json_({ ok: true });
    }

    case 'adm_dados': {
      const hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
      const desde = Utilities.formatDate(new Date(Date.now() - 120 * 864e5), tz, 'yyyy-MM-dd');
      const agenda = aba_(ABA_AGENDA, CABECALHO).getDataRange().getDisplayValues().slice(1)
        .filter(r => r[COL.id] && data_(r[COL.data]) >= desde)
        .map(r => ({ criado: r[0], data: data_(r[1]), hora: hora_(r[2]), servico: r[3], local: r[4], nome: r[5], tel: r[6],
          primeira: r[7], pagamento: r[8], queixa: r[9], status: r[10], id: r[11], dur: Number(r[12]) || DURACAO_PADRAO }));
      const bloqueios = aba_(ABA_BLOQUEIOS, ['Data', 'Hora', 'Motivo']).getDataRange().getDisplayValues().slice(1)
        .filter(r => r[0] && data_(r[0]) >= hoje).map(r => ({ data: data_(r[0]), hora: r[1] ? hora_(r[1]) : '', motivo: r[2] || '' }));
      const cidades = aba_(ABA_CIDADES, CAB_CIDADES).getDataRange().getDisplayValues().slice(1)
        .filter(r => r[0] && r[1] && data_(r[0]) >= hoje)
        .map(r => ({ data: data_(r[0]), cidade: String(r[1]).trim(), ini: r[2] ? hora_(r[2]) : '08:00', fim: r[3] ? hora_(r[3]) : '22:00' }));
      return json_({ ok: true, hoje: hoje, pacientes: objetos_(ABA_PAC, CAB_PAC), sessoes: objetos_(ABA_SES, CAB_SES),
        agenda: agenda, bloqueios: bloqueios, cidades: cidades });
    }

    case 'adm_salvar': {
      const t = TABELAS[d.tabela];
      if (!t || !d.registro || typeof d.registro !== 'object') return json_({ ok: false, motivo: 'invalido' });
      return json_({ ok: true, registro: salvar_(t[0], t[1], d.registro, tz) });
    }

    case 'adm_excluir': {
      const t = TABELAS[d.tabela];
      if (!t || !d.id) return json_({ ok: false, motivo: 'invalido' });
      excluirOnde_(t[0], t[1], 'ID', d.id);
      if (d.tabela === 'pacientes') excluirOnde_(ABA_SES, CAB_SES, 'Paciente ID', d.id);
      return json_({ ok: true });
    }

    case 'adm_status': {
      const aba = aba_(ABA_AGENDA, CABECALHO), v = aba.getDataRange().getDisplayValues();
      for (let i = 1; i < v.length; i++) if (v[i][COL.id] === d.id) {
        aba.getRange(i + 1, COL.status + 1).setValue(txt_(d.status));
        return json_({ ok: true });
      }
      return json_({ ok: false, motivo: 'nao_encontrado' });
    }

    case 'adm_bloqueio_add': {
      const data = data_(d.data), hora = d.hora ? hora_(d.hora) : '';
      if (!/^\d{4}-\d{2}-\d{2}$/.test(data)) return json_({ ok: false, motivo: 'invalido' });
      aba_(ABA_BLOQUEIOS, ['Data', 'Hora', 'Motivo']).appendRow(["'" + br_(data), hora ? "'" + hora : '', txt_(d.motivo)]);
      return json_({ ok: true });
    }
    case 'adm_bloqueio_del': {
      const aba = aba_(ABA_BLOQUEIOS, ['Data', 'Hora', 'Motivo']), v = aba.getDataRange().getDisplayValues();
      for (let i = v.length - 1; i >= 1; i--)
        if (data_(v[i][0]) === d.data && (v[i][1] ? hora_(v[i][1]) : '') === (d.hora || '')) { aba.deleteRow(i + 1); return json_({ ok: true }); }
      return json_({ ok: false, motivo: 'nao_encontrado' });
    }

    case 'adm_cidade_add': {
      const data = data_(d.data);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(data) || !d.cidade) return json_({ ok: false, motivo: 'invalido' });
      aba_(ABA_CIDADES, CAB_CIDADES).appendRow(["'" + br_(data), txt_(d.cidade), "'" + hora_(d.ini || '08:00'), "'" + hora_(d.fim || '22:00')]);
      return json_({ ok: true });
    }
    case 'adm_cidade_del': {
      const aba = aba_(ABA_CIDADES, CAB_CIDADES), v = aba.getDataRange().getDisplayValues();
      for (let i = v.length - 1; i >= 1; i--)
        if (data_(v[i][0]) === d.data && String(v[i][1]).trim() === d.cidade && hora_(v[i][2] || '08:00') === hora_(d.ini || '08:00')) {
          aba.deleteRow(i + 1); return json_({ ok: true });
        }
      return json_({ ok: false, motivo: 'nao_encontrado' });
    }
  }
  return json_({ ok: false, motivo: 'acao' });
}

/** Lê uma aba inteira como lista de objetos { cabeçalho: valor }. */
function objetos_(nome, cab) {
  const v = aba_(nome, cab).getDataRange().getDisplayValues();
  const h = v[0];
  return v.slice(1).filter(r => r[0]).map(r => { const o = {}; h.forEach((c, i) => { if (c) o[c] = r[i]; }); return o; });
}

/** Cria ou atualiza uma linha pelo ID. Colunas novas são criadas sozinhas. */
function salvar_(nome, cab, reg, tz) {
  const s = aba_(nome, cab);
  let h = s.getRange(1, 1, 1, s.getLastColumn()).getDisplayValues()[0];
  const novas = Object.keys(reg).filter(k => k && k.length <= 80 && h.indexOf(k) < 0);
  if (novas.length) {
    s.getRange(1, h.length + 1, 1, novas.length).setValues([novas]).setFontWeight('bold');
    h = h.concat(novas);
  }
  const ultima = s.getLastRow();
  const ids = ultima > 1 ? s.getRange(2, 1, ultima - 1, 1).getDisplayValues().map(r => r[0]) : [];
  if (!reg.ID) reg.ID = Utilities.getUuid().slice(0, 8);
  const i = ids.indexOf(String(reg.ID));
  const antes = i < 0 ? null : s.getRange(i + 2, 1, 1, h.length).getDisplayValues()[0];
  const agora = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm');
  reg['Atualizado em'] = agora;
  if (!antes) reg['Criado em'] = agora;
  const linha = h.map((c, j) => {
    if (c in reg) return cel_(reg[c]);
    return antes ? cel_(antes[j]) : '';
  });
  if (antes) s.getRange(i + 2, 1, 1, h.length).setValues([linha]);
  else s.appendRow(linha);
  const o = {};
  h.forEach((c, j) => { if (c) o[c] = String(linha[j]).replace(/^'/, ''); });
  return o;
}

function excluirOnde_(nome, cab, coluna, valor) {
  const s = aba_(nome, cab), v = s.getDataRange().getDisplayValues();
  const j = v[0].indexOf(coluna);
  if (j < 0) return;
  for (let i = v.length - 1; i >= 1; i--) if (v[i][j] === String(valor)) s.deleteRow(i + 1);
}

function cel_(v) {
  const s = String(v == null ? '' : v).slice(0, 45000);
  return s ? "'" + s : '';   // o apóstrofo guarda como texto (datas e telefones não mudam de formato)
}
function br_(iso) { const p = iso.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
function hash_(t) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t, Utilities.Charset.UTF_8));
}
function sairTodos_() {
  const p = PropertiesService.getScriptProperties(), props = p.getProperties();
  Object.keys(props).forEach(k => { if (k.indexOf('tk_') === 0) p.deleteProperty(k); });
}

/* ---------- auxiliares ---------- */
function aba_(nome, cab) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(nome);
  if (!s) { s = ss.insertSheet(nome); s.appendRow(cab); s.setFrozenRows(1); s.getRange(1, 1, 1, cab.length).setFontWeight('bold'); }
  return s;
}
function lerBloqueios_() {
  return aba_(ABA_BLOQUEIOS, ['Data', 'Hora', 'Motivo']).getDataRange().getDisplayValues().slice(1)
    .filter(r => r[0]).map(r => ({ data: data_(r[0]), hora: r[1] ? hora_(r[1]) : '' }));
}
function data_(v) {
  v = String(v).trim();
  let m = v.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + pad_(m[2]) + '-' + pad_(m[3]);
  m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + '-' + pad_(m[2]) + '-' + pad_(m[1]);
  return v;
}
function hora_(v) { const m = String(v).match(/(\d{1,2}):(\d{2})/); return m ? pad_(m[1]) + ':' + m[2] : String(v).trim(); }
function min_(h) { const p = String(h).split(':'); return Number(p[0]) * 60 + Number(p[1] || 0); }
function pad_(n) { return ('0' + n).slice(-2); }
function cancelado_(s) { return String(s).trim().toLowerCase().indexOf('cancel') === 0; }
function digitos_(s) { return String(s || '').replace(/\D/g, ''); }
function txt_(v) { const s = String(v == null ? '' : v).slice(0, 500); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
