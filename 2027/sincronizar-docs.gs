/**
 * Leva os cards do calendário 2027 para os docs de cada mês.
 *
 * No doc, cada dia é uma faixa (tabela de uma célula) com o texto "01/01 - sexta:".
 * Quando o dia tem card no calendário, a faixa fica com a cor do post-it e ganha o texto
 * do card ao lado:  "04/01 - segunda:  MI · Lançamento Yulma Garcia".
 * Quando o card sai daquele dia, a faixa volta a ser cinza só com a data.
 * Só a faixa do dia é alterada; Responsável, Status, Conteúdo etc. nunca são tocados.
 *
 * O doc de cada mês é o link colado no quadro "Doc de <mês>" do calendário.
 *
 * Ele roda de dois jeitos:
 * - na hora, chamado pelo calendário sempre que um card é criado, editado, arrastado ou excluído;
 * - sozinho a cada 10 minutos, como garantia.
 *
 * Como instalar (uma vez só, com uma conta que veja a planilha e edite os docs):
 * 1. Acesse https://script.google.com e clique em "Novo projeto".
 * 2. Apague o que estiver lá e cole este arquivo inteiro. Salve.
 * 3. Escolha a função "instalar" no menu de cima, clique em "Executar" e autorize o acesso.
 *    Ela já sincroniza uma vez e deixa o programa rodando sozinho a cada 10 minutos.
 * 4. Clique em "Implantar" > "Nova implantação" > engrenagem > "App da Web".
 *    Executar como: "Eu". Quem pode acessar: "Qualquer pessoa". Clique em "Implantar".
 * 5. Copie o "URL do app da Web" (termina em /exec) e mande para quem cuida do calendário,
 *    para ele ser colocado no site. Esse link só manda sincronizar; não dá acesso a nada.
 * 6. Para sincronizar na hora, à mão, escolha a função "sincronizar" e clique em "Executar".
 *
 * Se mudar este código depois, vá em "Implantar" > "Gerenciar implantações" > lápis >
 * Versão: "Nova versão" > "Implantar". Assim o link continua o mesmo.
 */

const PLANILHA_ID = '1ccXJWkewhmz7a03kX8YXopRA7zSPhZcB3ydm67NaYxM';
const MINUTOS = 10; // de quanto em quanto tempo roda sozinho (1, 5, 10, 15 ou 30)

// Mesmas cores dos post-its do calendário 2027: fundo pastel e letra na mesma cor, mais escura
const CORES = {
  MI: { fundo: '#f6cdc9', letra: '#8a2119' },
  CL: { fundo: '#e2d8f8', letra: '#4c3196' },
  PE: { fundo: '#d3e4f4', letra: '#1c4e7a' },
  RE: { fundo: '#f9e9b0', letra: '#6b4f00' },
  TC: { fundo: '#dcebc8', letra: '#3e5e16' },
  DP: { fundo: '#fbdac6', letra: '#883d12' },
  RW: { fundo: '#ebe1d8', letra: '#4f3e30' },
  RS: { fundo: '#f9d7e7', letra: '#852755' },
  EV: { fundo: '#cbebe7', letra: '#175a54' },
};
// Como a faixa é no doc quando o dia não tem card
const SEM_CARD = { fundo: '#f2f2f2', letra: '#8a8480' };

function instalar() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sincronizar')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sincronizar').timeBased().everyMinutes(MINUTOS).create();
  sincronizar();
}

/** Chamado pelo calendário depois de cada mudança: {"meses": ["2027-01", "2027-03"]} */
function doPost(e) {
  let meses = null;
  try {
    const dados = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (Array.isArray(dados.meses)) meses = dados.meses;
  } catch (erro) { /* sem meses: sincroniza todos */ }
  return ContentService.createTextOutput(sincronizar(meses, 25000));
}

/**
 * ?links=1 devolve os links dos docs de cada mês para o calendário mostrar no quadro "Doc do mês"
 * (a planilha guarda os meses como data, e o calendário não consegue ler essas linhas de texto sozinho).
 * Sem parâmetro, abrir o link do app da Web no navegador sincroniza (útil para testar).
 */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.links) {
    return ContentService.createTextOutput(JSON.stringify(linksDosDocs(SpreadsheetApp.openById(PLANILHA_ID))))
      .setMimeType(ContentService.MimeType.JSON);
  }
  const meses = p.meses ? p.meses.split(',') : null;
  return ContentService.createTextOutput(sincronizar(meses, 25000));
}

/**
 * meses: lista "AAAA-MM" para atualizar só esses docs (vazio = todos os meses com link).
 * espera: quanto tempo aguardar se outra sincronização estiver rodando.
 */
function sincronizar(meses, espera) {
  const filtro = Array.isArray(meses) ? meses.filter(m => /^\d{4}-\d{2}$/.test(m)) : null;
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(typeof espera === 'number' ? espera : 1000)) return 'ocupado'; // já tem uma sincronização rodando
  try {
    const planilha = SpreadsheetApp.openById(PLANILHA_ID);
    const porData = cardsPorData(planilha);
    const docs = linksDosDocs(planilha);
    Object.keys(docs).filter(mes => !filtro || filtro.indexOf(mes) >= 0).forEach(mes => {
      try {
        const alteradas = atualizarDoc(docs[mes], mes.slice(0, 4), porData);
        console.log(`${mes}: ${alteradas} dia(s) atualizado(s)`);
      } catch (e) {
        console.warn(`${mes}: não consegui abrir ou atualizar o doc (${e.message})`);
      }
    });
    return 'ok';
  } finally {
    trava.releaseLock();
  }
}

/** { "2027-01-04": [{ cat: "MI", texto: "MI · Lançamento Yulma Garcia" }, ...] } */
function cardsPorData(planilha) {
  const linhas = planilha.getSheetByName('eventos').getDataRange().getDisplayValues().slice(1);
  const porData = {};
  linhas.forEach(([id, data, texto, cat]) => {
    if (!id || !/^\d{4}-\d{2}-\d{2}$/.test(data)) return;
    const c = siglaAtual(cat);
    if (!porData[data]) porData[data] = [];
    porData[data].push({ cat: c, texto: rotulo(texto, c) });
  });
  return porData;
}

/** { "2027-01": "https://docs.google.com/..." } a partir das linhas doc-AAAA-MM da aba observacoes */
function linksDosDocs(planilha) {
  const linhas = planilha.getSheetByName('observacoes').getDataRange().getDisplayValues().slice(1);
  const docs = {};
  linhas.forEach(([chave, link]) => {
    const m = /^doc-(\d{4}-\d{2})$/.exec(String(chave).trim());
    if (!m) return;
    if (String(link).trim()) docs[m[1]] = String(link).trim(); // a última linha vale
    else delete docs[m[1]];
  });
  return docs;
}

function atualizarDoc(link, ano, porData) {
  const doc = DocumentApp.openByUrl(link);
  let alteradas = 0;
  doc.getBody().getTables().forEach(tabela => {
    if (tabela.getNumRows() !== 1 || tabela.getRow(0).getNumCells() !== 1) return;
    const celula = tabela.getCell(0, 0);
    if (celula.getNumChildren() < 1 || celula.getChild(0).getType() !== DocumentApp.ElementType.PARAGRAPH) return;
    const paragrafo = celula.getChild(0).asParagraph();
    const atual = paragrafo.getText();
    const m = /^\s*(\d{1,2})\/(\d{1,2})\s*-\s*([^:\n]+):/.exec(atual);
    if (!m) return;

    const data = `${ano}-${doisDigitos(m[2])}-${doisDigitos(m[1])}`;
    const cabecalho = m[0].trim(); // "04/01 - segunda:"
    const cards = porData[data] || [];
    const separador = '   ';
    const novo = cabecalho + (cards.length ? '  ' + cards.map(c => c.texto).join(separador) : '');
    const cor = cards.length ? (CORES[cards[0].cat] || SEM_CARD) : SEM_CARD;

    if (atual.trim() === novo && String(celula.getBackgroundColor() || '').toLowerCase() === cor.fundo) return;

    // guarda a fonte e o tamanho atuais da faixa para manter o mesmo visual
    const antes = paragrafo.editAsText();
    const fonte = antes.getFontFamily(0), tamanho = antes.getFontSize(0);

    celula.setBackgroundColor(cor.fundo);
    paragrafo.setText(novo);
    const texto = paragrafo.editAsText();
    if (fonte) texto.setFontFamily(fonte);
    if (tamanho) texto.setFontSize(tamanho);
    texto.setBold(false).setForegroundColor(cor.letra);
    texto.setBold(0, cabecalho.length - 1, true);
    let pos = cabecalho.length + 2;
    cards.forEach(c => {
      const fim = pos + c.texto.length - 1;
      const corCard = (CORES[c.cat] || SEM_CARD).letra;
      texto.setForegroundColor(pos, fim, corCard);
      texto.setBold(pos, pos + c.cat.length - 1, true); // a sigla em negrito, o resto normal
      pos = fim + 1 + separador.length;
    });
    alteradas++;
  });
  return alteradas;
}

/** "MI — Lançamento Yulma Garcia" vira "MI · Lançamento Yulma Garcia" (como aparece no calendário) */
function rotulo(texto, cat) {
  const m = /^\s*([A-Za-z]{2})\s*[—–-]\s*/.exec(texto);
  const resto = m && CORES[siglaAtual(m[1].toUpperCase())] ? texto.slice(m[0].length) : texto;
  return `${cat} · ${resto.trim()}`;
}

/** Cards antigos de "Meeting com especialista" (ME) contam como Papo com Especialista (PE) */
function siglaAtual(cat) {
  const c = String(cat || '').trim().toUpperCase();
  return c === 'ME' ? 'PE' : c;
}

function doisDigitos(n) {
  return String(n).padStart(2, '0');
}
