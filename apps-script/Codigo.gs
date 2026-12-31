/*
  Recebe as respostas do quiz e grava na planilha.

  A primeira rodada fica como está, na aba "Respostas".
  A segunda rodada vai para a aba "Respostas 2", que o script cria sozinho.
*/

// Só preencha se este script NÃO foi aberto por Extensões > Apps Script dentro da planilha.
// É o trecho do link da planilha que fica entre /d/ e /edit.
const PLANILHA_ID = "";

const ABAS = { 1: "Respostas", 2: "Respostas 2" };

// Abra a URL do app no navegador para conferir se a versão nova está no ar
function doGet() {
  return ContentService.createTextOutput("Tudo certo: o script da segunda rodada está no ar.");
}

function doPost(e) {
  const trava = LockService.getScriptLock();
  try {
    trava.waitLock(20000);
    const dados = JSON.parse(e.postData.contents);
    const nomeAba = ABAS[dados.rodada || 1];
    if (!nomeAba || !dados.id || !Array.isArray(dados.respostas) || !dados.respostas.length || dados.respostas.length > 100) {
      throw new Error("Dados inválidos");
    }
    gravar(nomeAba, String(dados.id), dados.respostas);
    return responder({ ok: true });
  } catch (erro) {
    console.error(erro);
    return responder({ ok: false });
  } finally {
    trava.releaseLock();
  }
}

function gravar(nomeAba, id, respostas) {
  const planilha = PLANILHA_ID ? SpreadsheetApp.openById(PLANILHA_ID) : SpreadsheetApp.getActiveSpreadsheet();
  const aba = planilha.getSheetByName(nomeAba) || planilha.insertSheet(nomeAba);

  // Cada pergunta tem a sua coluna. Pergunta nova ganha coluna no fim.
  const ultima = aba.getLastColumn();
  const cabecalho = ultima ? aba.getRange(1, 1, 1, ultima).getValues()[0].map(String) : [];
  const antes = cabecalho.length;
  ["Data", "ID"].concat(respostas.map(r => String(r.pergunta))).forEach(titulo => {
    if (!cabecalho.includes(titulo)) cabecalho.push(titulo);
  });
  const faltam = cabecalho.length - aba.getMaxColumns();
  if (faltam > 0) aba.insertColumnsAfter(aba.getMaxColumns(), faltam);
  if (cabecalho.length > antes) {
    aba.getRange(1, 1, 1, cabecalho.length).setValues([cabecalho.map(comoTexto)]).setFontWeight("bold").setWrap(true);
    aba.setFrozenRows(1);
  }

  const linha = cabecalho.map(() => "");
  linha[cabecalho.indexOf("Data")] = new Date();
  linha[cabecalho.indexOf("ID")] = comoTexto(id);
  respostas.forEach(r => { linha[cabecalho.indexOf(String(r.pergunta))] = comoTexto(r.resposta); });

  // Se o mesmo envio chegar de novo, atualiza a linha em vez de duplicar
  const totalLinhas = aba.getLastRow();
  const ids = aba.getRange(1, cabecalho.indexOf("ID") + 1, totalLinhas, 1).getValues().map(l => String(l[0]));
  const repetida = ids.indexOf(id);
  const destino = repetida > 0 ? repetida + 1 : totalLinhas + 1;
  if (destino > aba.getMaxRows()) aba.insertRowAfter(aba.getMaxRows());
  aba.getRange(destino, 1, 1, linha.length).setValues([linha]).setWrap(true).setVerticalAlignment("top");
}

// O apóstrofo faz a planilha guardar como texto, sem virar fórmula, número ou data
function comoTexto(valor) {
  return "'" + String(valor == null ? "" : valor).slice(0, 5000);
}

function responder(objeto) {
  return ContentService.createTextOutput(JSON.stringify(objeto)).setMimeType(ContentService.MimeType.JSON);
}
