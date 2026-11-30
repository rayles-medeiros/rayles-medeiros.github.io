/**
 * AGENDA ONLINE – Rayles Medeiros Fisioterapia
 * Cole este código em: Planilha Google > Extensões > Apps Script.
 * Depois rode a função "configurar" uma vez e publique como "App da Web".
 */

const ABA_AGENDA = 'Agendamentos';
const ABA_BLOQUEIOS = 'Bloqueios';
const CABECALHO = ['Criado em', 'Data', 'Hora', 'Tratamento', 'Local', 'Nome', 'WhatsApp',
  'Primeira consulta', 'Pagamento', 'Queixa', 'Status', 'ID'];
const COL = { data: 1, hora: 2, nome: 5, tel: 6, status: 10, id: 11 }; // índices (base 0)

/** Rode esta função uma vez para criar as abas. */
function configurar() {
  aba_(ABA_AGENDA, CABECALHO);
  aba_(ABA_BLOQUEIOS, ['Data (ex.: 25/12/2026)', 'Hora (opcional, ex.: 14:00)', 'Motivo']);
}

/** Consulta: devolve só os horários ocupados (sem dados pessoais) e os bloqueios. */
function doGet(e) {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const linhas = aba_(ABA_AGENDA, CABECALHO).getDataRange().getDisplayValues().slice(1);
  const ocupados = linhas
    .filter(r => r[COL.id] && !cancelado_(r[COL.status]) && data_(r[COL.data]) >= hoje)
    .map(r => data_(r[COL.data]) + ' ' + hora_(r[COL.hora]));
  const bloqueios = lerBloqueios_();
  const ids = String((e && e.parameter && e.parameter.ids) || '').split(',').filter(String);
  const status = {};
  if (ids.length) linhas.forEach(r => { if (ids.indexOf(r[COL.id]) >= 0) status[r[COL.id]] = r[COL.status]; });
  return json_({ ok: true, ocupados: ocupados, bloqueios: bloqueios, status: status });
}

/** Reserva ou cancelamento. Usa trava para dois pacientes não pegarem o mesmo horário. */
function doPost(e) {
  const trava = LockService.getScriptLock();
  trava.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const aba = aba_(ABA_AGENDA, CABECALHO);
    const linhas = aba.getDataRange().getDisplayValues();

    if (d.acao === 'cancelar') {
      for (let i = 1; i < linhas.length; i++) {
        if (linhas[i][COL.id] === d.id && digitos_(linhas[i][COL.tel]) === digitos_(d.tel)) {
          aba.getRange(i + 1, COL.status + 1).setValue('Cancelado');
          return json_({ ok: true });
        }
      }
      return json_({ ok: false, motivo: 'nao_encontrado' });
    }

    const data = data_(d.data), hora = hora_(d.hora);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(data) || !/^\d{2}:\d{2}$/.test(hora) || !d.id) {
      return json_({ ok: false, motivo: 'invalido' });
    }
    const ocupado = linhas.slice(1).some(r =>
      r[COL.id] && !cancelado_(r[COL.status]) && data_(r[COL.data]) === data && hora_(r[COL.hora]) === hora);
    const bloqueado = lerBloqueios_().some(b => b.data === data && (!b.hora || b.hora === hora));
    if (ocupado || bloqueado) return json_({ ok: false, motivo: 'ocupado' });

    aba.appendRow([new Date(), "'" + data, "'" + hora, txt_(d.servico), txt_(d.local), txt_(d.nome),
      txt_(d.tel), txt_(d.primeira), txt_(d.pagamento), txt_(d.queixa), 'Aguardando', txt_(d.id)]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, motivo: 'erro', detalhe: String(err) });
  } finally {
    trava.releaseLock();
  }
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
function pad_(n) { return ('0' + n).slice(-2); }
function cancelado_(s) { return String(s).trim().toLowerCase().indexOf('cancel') === 0; }
function digitos_(s) { return String(s || '').replace(/\D/g, ''); }
function txt_(v) { const s = String(v == null ? '' : v).slice(0, 500); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
