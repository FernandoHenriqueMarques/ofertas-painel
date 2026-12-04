/**
 * API do Painel de Ofertas (POC) — Google Apps Script vinculado à planilha.
 *
 * GET  ?action=list                      → { ok, ofertas: [...] }
 * POST { token, id, status }             → { ok, oferta }   (status: sim | nao | pendente)
 *
 * O POST é enviado como text/plain pelo site para evitar preflight CORS.
 * Chave de acesso: Propriedades do projeto → TOKEN (se vazia, não exige chave).
 */
var ABA = 'ofertas';
var STATUS_VALIDOS = ['pendente', 'sim', 'nao'];

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'list';
    if (action !== 'list') return json_({ ok: false, erro: 'acao_invalida' });
    return json_({ ok: true, ofertas: lerOfertas_() });
  } catch (err) {
    return json_({ ok: false, erro: String(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    var token = PropertiesService.getScriptProperties().getProperty('TOKEN');
    if (token && body.token !== token) return json_({ ok: false, erro: 'chave_invalida' });

    if (STATUS_VALIDOS.indexOf(body.status) < 0) return json_({ ok: false, erro: 'status_invalido' });

    var sh = SpreadsheetApp.getActive().getSheetByName(ABA);
    var dados = sh.getDataRange().getDisplayValues();
    var cab = dados[0];
    var cId = cab.indexOf('id'), cStatus = cab.indexOf('status'), cDecidido = cab.indexOf('decidido_em');

    for (var i = 1; i < dados.length; i++) {
      if (dados[i][cId] === String(body.id)) {
        var quando = body.status === 'pendente' ? '' :
          Utilities.formatDate(new Date(), 'America/Fortaleza', 'yyyy-MM-dd HH:mm');
        sh.getRange(i + 1, cStatus + 1).setValue(body.status);
        sh.getRange(i + 1, cDecidido + 1).setValue(quando);
        dados[i][cStatus] = body.status;
        dados[i][cDecidido] = quando;
        return json_({ ok: true, oferta: linhaParaObjeto_(cab, dados[i]) });
      }
    }
    return json_({ ok: false, erro: 'oferta_nao_encontrada' });
  } catch (err) {
    return json_({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function lerOfertas_() {
  var dados = SpreadsheetApp.getActive().getSheetByName(ABA).getDataRange().getDisplayValues();
  var cab = dados[0];
  var out = [];
  for (var i = 1; i < dados.length; i++) {
    if (dados[i][0]) out.push(linhaParaObjeto_(cab, dados[i]));
  }
  return out;
}

function linhaParaObjeto_(cab, linha) {
  var o = {};
  for (var j = 0; j < cab.length; j++) o[cab[j]] = linha[j];
  return o;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
