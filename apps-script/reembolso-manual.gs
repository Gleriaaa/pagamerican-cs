/* ============================================================
   Reembolso manual · planilha interna (só Gabriel e Victor)
   ------------------------------------------------------------
   Enquanto a processadora estiver com problema, os agentes não
   fazem o refund no backoffice: eles enviam a solicitação pelo
   CS Tools (aba "Reembolso manual") e ela cai nesta planilha.
   - POST {chave, acao:"adicionar", ...} → grava a linha com
        "Pendente" e avisa por e-mail quem tem acesso à planilha.
        Se a order já tiver solicitação, NÃO grava e devolve as
        anteriores; o site só grava se o agente confirmar.
   - aoEditar → quando o Status vira Feito ou Recusado, preenche
        "Feito por" e "Feito em".
   - lembreteDiario() → todo dia, e-mail com os pendentes há
        LEMBRETE_DIAS_MIN dias ou mais.
   Como publicar: ver apps-script/README-reembolso-manual.md
   ============================================================ */

const CHAVE = "pa-rm-Dpo7cHcatm5IvGx7zsI5";   /* igual a RM_API_KEY no index.html */

/* A planilha é criada pela função configurar e o ID fica guardado no projeto.
   Só preencha PLANILHA_ID se quiser usar uma planilha que já existe. */
const PLANILHA_ID = "";
const ABA = "Reembolsos";

/* Quem recebe os avisos: todos com acesso de Editor à planilha (inclusive o dono).
   Para incluir alguém, compartilhe como Editor; para tirar, remova o acesso.
   AVISO_COPIA: e-mails fixos que recebem cópia, ex.: ["victor.silva@pagamerican.com.br"] */
const AVISO_COPIA = [];
const LEMBRETE_DIAS_MIN = 1;        /* lembrete lista pendentes há pelo menos N dias */
const LEMBRETE_HORA = 9;            /* hora do lembrete, no fuso abaixo */
const FUSO = "America/Sao_Paulo";
const REMETENTE = "PagAmerican · Reembolso manual";

const ST_PENDENTE = "Pendente", ST_FEITO = "Feito", ST_RECUSADO = "Recusado";

/* [chave, cabeçalho, largura] — a ordem aqui é a ordem das colunas na planilha */
const RCOLS = [
  ["protocolo", "Protocolo", 140], ["recebido", "Recebido em", 130], ["agente", "Agente", 130],
  ["order", "Order Number", 110], ["valor", "Valor do refund (US$)", 140], ["email", "E-mail do cliente", 230],
  ["processador", "Processador", 120], ["dataSolicitada", "Data solicitada", 120], ["obsAgente", "Observações do agente", 260],
  ["anteriores", "Solicitações anteriores", 190],
  ["status", "Status", 110], ["feitoPor", "Feito por", 200], ["feitoEm", "Feito em", 130], ["obs", "Observações", 260]
];
const COR = { pendente: "#fef7e0", feito: "#e6f4ea", recusado: "#fce8e6", alerta: "#fff4e5" };

/* ---------- utilitários ---------- */
function norm_(s) {
  return String(s == null ? "" : s).normalize("NFD").replace(/[̀-ͯ]/g, "")
    .toLowerCase().replace(/[^a-z0-9]/g, "");
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function orderKey_(s) { return String(s == null ? "" : s).replace(/[^0-9a-z-]/gi, "").toLowerCase(); }
function esc_(s) { return String(s == null ? "" : s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c])); }
function agora_() { return Utilities.formatDate(new Date(), FUSO, "dd/MM/yyyy HH:mm"); }
function idPlanilha_() {
  return PLANILHA_ID || PropertiesService.getScriptProperties().getProperty("REEMBOLSO_ID") || "";
}
function aba_() {
  const id = idPlanilha_();
  if (!id) throw new Error("A planilha ainda não foi criada: rode a função configurar no editor do script.");
  const ss = SpreadsheetApp.openById(id);
  return ss.getSheetByName(ABA) || ss.getSheets()[0];
}
/* índice (0-based) de cada coluna pelo cabeçalho da linha 1 */
function mapa_(sh) {
  const heads = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(norm_);
  const idx = {};
  RCOLS.forEach(c => { idx[c[0]] = heads.indexOf(norm_(c[1])); });
  ["order", "status"].forEach(k => {
    if (idx[k] < 0) throw new Error("Coluna \"" + RCOLS.find(c => c[0] === k)[1] + "\" não encontrada. Não renomeie as colunas da planilha.");
  });
  return { idx: idx, ncols: heads.length };
}
function link_(sh, linha) {
  return "https://docs.google.com/spreadsheets/d/" + idPlanilha_() + "/edit#gid=" + sh.getSheetId() + (linha ? "&range=A" + linha : "");
}
function valorNum_(v) {
  const n = Number(String(v == null ? "" : v).replace(/[^0-9.,-]/g, "").replace(/,(?=\d{3}\b)/g, "").replace(",", "."));
  return isFinite(n) ? n : NaN;
}
function dinheiro_(n) { return isFinite(n) ? "US$ " + n.toFixed(2) : "-"; }

/* ---------- novo pedido de reembolso ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (d.chave !== CHAVE) return json_({ ok: false, erro: "Chave inválida." });
    if (d.acao !== "adicionar") return json_({ ok: false, erro: "Ação desconhecida." });

    const order = orderKey_(d.orderNumber), valor = valorNum_(d.valor);
    if (!order) return json_({ ok: false, erro: "Informe o order number." });
    if (!(valor > 0)) return json_({ ok: false, erro: "Informe um valor de refund maior que zero." });
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(d.email || "").trim())) return json_({ ok: false, erro: "Informe um e-mail válido." });
    if (!String(d.processador || "").trim()) return json_({ ok: false, erro: "Informe o processador." });
    if (!String(d.agente || "").trim()) return json_({ ok: false, erro: "Informe o agente." });

    lock.waitLock(20000);
    const sh = aba_(), m = mapa_(sh), last = sh.getLastRow();

    /* mesmo protocolo de novo (clique duplo, reenvio do site) → não grava outra vez */
    let anteriores = [];
    if (last > 1) {
      const vals = sh.getRange(2, 1, last - 1, m.ncols).getDisplayValues();
      const g = (row, k) => (m.idx[k] >= 0 ? row[m.idx[k]] : "");
      if (d.protocolo && vals.some(r => g(r, "protocolo") === d.protocolo))
        return json_({ ok: true, jaExistia: true, protocolo: d.protocolo });
      anteriores = vals.filter(r => orderKey_(g(r, "order")) === order).map(r => ({
        protocolo: g(r, "protocolo"), recebido: g(r, "recebido"), agente: g(r, "agente"),
        valor: g(r, "valor"), status: g(r, "status")
      }));
    }

    /* pedido repetido: o site mostra as anteriores e só grava se o agente confirmar */
    if (anteriores.length && !d.confirmarRepetido)
      return json_({ ok: false, repetido: true, anteriores: anteriores });

    const resumoAnt = anteriores.length
      ? "⚠ " + anteriores.length + " (" + anteriores.map(a => a.recebido.slice(0, 10) + " " + a.valor + " " + a.status).join("; ") + ")"
      : "Nenhuma";
    const row = new Array(m.ncols).fill("");
    const put = (k, v) => { if (m.idx[k] >= 0) row[m.idx[k]] = v == null ? "" : v; };
    const texto = v => (v ? "'" + v : "");   /* apóstrofo = texto (order não vira número, data não vira outra data) */
    const protocolo = d.protocolo || "REM-" + Utilities.formatDate(new Date(), FUSO, "yyMMdd-HHmmss");
    put("protocolo", protocolo); put("recebido", texto(agora_())); put("agente", String(d.agente).trim());
    put("order", texto(String(d.orderNumber).trim())); put("valor", valor);
    put("email", String(d.email).trim()); put("processador", String(d.processador).trim());
    put("dataSolicitada", texto(d.dataSolicitada)); put("obsAgente", d.observacoes || "");
    put("anteriores", resumoAnt); put("status", ST_PENDENTE);
    sh.appendRow(row);
    const linha = sh.getLastRow();
    if (m.idx.valor >= 0) sh.getRange(linha, m.idx.valor + 1).setNumberFormat("#,##0.00");
    sh.getRange(linha, m.idx.status + 1).setBackground(COR.pendente);
    if (m.idx.anteriores >= 0) sh.getRange(linha, m.idx.anteriores + 1).setBackground(anteriores.length ? COR.alerta : null);

    let avisados = 0;
    try { avisados = avisarNovo_(sh, linha, d, valor, protocolo, resumoAnt); } catch (err) { console.error("Aviso por e-mail falhou: " + err); }
    return json_({ ok: true, protocolo: protocolo, avisados: avisados, repetido: anteriores.length > 0 });
  } catch (err) {
    return json_({ ok: false, erro: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* GET só responde se a chave está certa (serve para testar a URL). Não devolve dados. */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.chave !== CHAVE) return json_({ ok: false, erro: "Chave inválida." });
  return json_({ ok: true, servico: "reembolso-manual" });
}

/* ---------- avisos por e-mail ---------- */
/* Dono + editores da planilha, sem repetir. Os e-mails nunca trazem o e-mail do cliente. */
function destinatarios_(sh) {
  const ss = sh.getParent(), lista = [];
  try { const o = ss.getOwner(); if (o) lista.push(o.getEmail()); } catch (x) {}
  ss.getEditors().forEach(u => lista.push(u.getEmail()));
  AVISO_COPIA.forEach(x => lista.push(x));
  return lista.map(x => String(x || "").toLowerCase().trim()).filter((x, i, a) => x && a.indexOf(x) === i);
}
function enviar_(para, assunto, texto, html) {
  if (!para.length) { console.warn("Ninguém recebe o aviso: compartilhe a planilha como Editor."); return 0; }
  MailApp.sendEmail(para.join(","), assunto, texto, { htmlBody: html, name: REMETENTE });
  return para.length;
}

function avisarNovo_(sh, linha, d, valor, protocolo, resumoAnt) {
  const link = link_(sh, linha);
  const assunto = "Reembolso manual para fazer – Order " + d.orderNumber + " (" + dinheiro_(valor) + ")";
  const linhas = [["Protocolo", protocolo], ["Order Number", d.orderNumber], ["Valor do refund", dinheiro_(valor)],
    ["Processador", d.processador], ["Data solicitada", d.dataSolicitada], ["Agente", d.agente],
    ["Observações", d.observacoes], ["Solicitações anteriores", resumoAnt]];
  const texto = "Olá!\n\nChegou um reembolso manual para fazer:\n\n" +
    linhas.map(l => l[0] + ": " + (l[1] || "-")).join("\n") +
    "\n\nO e-mail do cliente está na planilha. Depois de fazer o refund, mude o Status para Feito (ou Recusado, com o motivo em Observações):\n" + link;
  const html = "<p>Olá!</p><p>Chegou um reembolso manual para fazer:</p>" +
    "<table cellpadding='4' style='border-collapse:collapse'>" +
    linhas.map(l => "<tr><td style='color:#666'>" + l[0] + "</td><td><b" +
      (l[0] === "Solicitações anteriores" && /^⚠/.test(l[1]) ? " style='color:#b54708'" : "") + ">" + esc_(l[1] || "-") + "</b></td></tr>").join("") +
    "</table><p>O e-mail do cliente está na planilha. Depois de fazer o refund, mude o <b>Status</b> para <b>Feito</b> (ou <b>Recusado</b>, com o motivo em Observações).</p>" +
    "<p><a href='" + link + "'>Abrir a linha na planilha</a></p>";
  return enviar_(destinatarios_(sh), assunto, texto, html);
}

/* "15/12/2026 10:30" → dias desde então */
function diasDesde_(txt) {
  const m = String(txt || "").match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (!m) return null;
  const dt = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  return Math.floor((Date.now() - dt.getTime()) / 86400000);
}

/* Todo dia: lista os pendentes há LEMBRETE_DIAS_MIN dias ou mais. */
function lembreteDiario() {
  const sh = aba_(), m = mapa_(sh), last = sh.getLastRow();
  if (last <= 1) return;
  const vals = sh.getRange(2, 1, last - 1, m.ncols).getDisplayValues();
  const g = (row, k) => (m.idx[k] >= 0 ? row[m.idx[k]] : "");
  const pend = vals.map((row, i) => ({
    linha: i + 2, order: g(row, "order"), valor: g(row, "valor"), processador: g(row, "processador"),
    recebido: g(row, "recebido"), agente: g(row, "agente"), dias: diasDesde_(g(row, "recebido")), status: g(row, "status")
  })).filter(r => r.order && norm_(r.status) === norm_(ST_PENDENTE) && (r.dias == null || r.dias >= LEMBRETE_DIAS_MIN))
    .sort((a, b) => (b.dias || 0) - (a.dias || 0));
  if (!pend.length) return;

  const total = pend.reduce((s, r) => s + (valorNum_(r.valor) || 0), 0);
  const MAX = 50, lista = pend.slice(0, MAX), resto = pend.length - lista.length;
  const link = link_(sh);
  const assunto = "Lembrete: " + pend.length + " reembolso" + (pend.length > 1 ? "s" : "") + " manual" + (pend.length > 1 ? "is" : "") +
    " pendente" + (pend.length > 1 ? "s" : "") + " (" + dinheiro_(total) + ")";
  const texto = "Olá!\n\nEstes reembolsos manuais ainda estão pendentes:\n\n" +
    lista.map(r => "- Order " + r.order + " | US$ " + r.valor + " | " + r.processador + " | pedido em " + r.recebido +
      (r.dias != null ? " (" + r.dias + " dia" + (r.dias === 1 ? "" : "s") + ")" : "") + " | " + r.agente).join("\n") +
    (resto > 0 ? "\n...e mais " + resto + "." : "") + "\n\nPlanilha: " + link;
  const html = "<p>Olá!</p><p>Estes reembolsos manuais ainda estão <b>pendentes</b>:</p>" +
    "<table cellpadding='5' style='border-collapse:collapse;font-size:13px'><tr style='background:#f2f4f7'><th align='left'>Order</th><th align='right'>Valor (US$)</th><th align='left'>Processador</th><th align='left'>Pedido em</th><th align='left'>Agente</th></tr>" +
    lista.map(r => "<tr style='border-top:1px solid #e4e7ec'><td><a href='" + link_(sh, r.linha) + "'><b>" + esc_(r.order) + "</b></a></td><td align='right'>" + esc_(r.valor) + "</td><td>" + esc_(r.processador) +
      "</td><td>" + esc_(r.recebido) + (r.dias != null ? " <span style='color:#b54708'>(" + r.dias + " d)</span>" : "") + "</td><td>" + esc_(r.agente) + "</td></tr>").join("") +
    "</table>" + (resto > 0 ? "<p>...e mais " + resto + " na planilha.</p>" : "") +
    "<p>Total pendente: <b>" + dinheiro_(total) + "</b>. <a href='" + link + "'>Abrir a planilha</a></p>";
  enviar_(destinatarios_(sh), assunto, texto, html);
}

/* ---------- edição na planilha: Status → Feito por / Feito em ---------- */
function aoEditar(e) {
  try {
    const sh = e.range.getSheet();
    if (sh.getName() !== ABA) return;
    const m = mapa_(sh), col = m.idx.status + 1;
    if (e.range.getColumn() > col || e.range.getLastColumn() < col) return;
    const quem = (e.user && e.user.getEmail && e.user.getEmail()) || Session.getActiveUser().getEmail() || "";
    for (let r = Math.max(2, e.range.getRow()); r <= e.range.getLastRow(); r++) {
      const st = norm_(sh.getRange(r, col).getDisplayValue());
      const cor = st === norm_(ST_FEITO) ? COR.feito : st === norm_(ST_RECUSADO) ? COR.recusado : st === norm_(ST_PENDENTE) ? COR.pendente : null;
      sh.getRange(r, col).setBackground(cor);
      if (st === norm_(ST_FEITO) || st === norm_(ST_RECUSADO)) {
        if (m.idx.feitoPor >= 0) sh.getRange(r, m.idx.feitoPor + 1).setValue(quem);
        if (m.idx.feitoEm >= 0) sh.getRange(r, m.idx.feitoEm + 1).setValue("'" + agora_());
      } else {
        if (m.idx.feitoPor >= 0) sh.getRange(r, m.idx.feitoPor + 1).clearContent();
        if (m.idx.feitoEm >= 0) sh.getRange(r, m.idx.feitoEm + 1).clearContent();
      }
    }
  } catch (err) {
    console.error("aoEditar: " + err);
  }
}

/* ---------- configuração (rode pelo editor) ---------- */
/* Cria a planilha (se ainda não existir), formata e instala os gatilhos. Pode rodar de novo sem problema. */
function configurar() {
  let id = idPlanilha_(), ss;
  if (id) ss = SpreadsheetApp.openById(id);
  else {
    ss = SpreadsheetApp.create("Reembolsos manuais — PagAmerican (interno)");
    id = ss.getId();
    PropertiesService.getScriptProperties().setProperty("REEMBOLSO_ID", id);
  }
  ss.setSpreadsheetTimeZone(FUSO);
  let sh = ss.getSheetByName(ABA);
  if (!sh) { sh = ss.getSheets()[0]; sh.setName(ABA); }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, RCOLS.length).setValues([RCOLS.map(c => c[1])])
      .setFontWeight("bold").setBackground("#1f3a5f").setFontColor("#ffffff").setWrap(true).setVerticalAlignment("middle");
    sh.setFrozenRows(1);
    sh.setRowHeight(1, 36);
    RCOLS.forEach((c, i) => sh.setColumnWidth(i + 1, c[2]));
  }
  const m = mapa_(sh);
  const regra = SpreadsheetApp.newDataValidation().requireValueInList([ST_PENDENTE, ST_FEITO, ST_RECUSADO], true).setAllowInvalid(false).build();
  sh.getRange(2, m.idx.status + 1, sh.getMaxRows() - 1, 1).setDataValidation(regra);
  if (m.idx.valor >= 0) sh.getRange(2, m.idx.valor + 1, sh.getMaxRows() - 1, 1).setNumberFormat("#,##0.00");
  sh.getRange(1, 1, sh.getMaxRows(), RCOLS.length).setFontFamily("Arial");

  ScriptApp.getProjectTriggers()
    .filter(t => ["aoEditar", "lembreteDiario"].indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("aoEditar").forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger("lembreteDiario").timeBased().everyDays(1).atHour(LEMBRETE_HORA).inTimezone(FUSO).create();

  console.log("Planilha pronta: " + ss.getUrl());
  console.log("Recebem os avisos: " + (destinatarios_(sh).join(", ") || "ninguém ainda"));
}

/* Manda para VOCÊ um e-mail de teste (libera a permissão de e-mail na 1ª vez) e mostra quem recebe os avisos. */
function testarAviso() {
  const eu = Session.getEffectiveUser().getEmail();
  try { console.log("Recebem os avisos: " + (destinatarios_(aba_()).join(", ") || "ninguém (compartilhe a planilha como Editor)")); }
  catch (err) { console.log("Planilha: " + err); }
  MailApp.sendEmail(eu, "[TESTE] Reembolso manual para fazer – Order TEST-0001 (US$ 1.00)",
    "Teste do aviso de reembolso manual. Se este e-mail chegou, o envio de avisos está funcionando.",
    { name: REMETENTE, htmlBody: "<p><b>Teste do aviso de reembolso manual.</b> Se este e-mail chegou, o envio de avisos está funcionando.</p>" });
  console.log("E-mail de teste enviado para " + eu + ". Cota restante hoje: " + MailApp.getRemainingDailyQuota());
}

/* Desliga o lembrete diário e o preenchimento automático (a planilha não é apagada). */
function desligar() {
  ScriptApp.getProjectTriggers()
    .filter(t => ["aoEditar", "lembreteDiario"].indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));
}
