// Monta o HTML do e-mail diário e envia pelo Resend.
const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const br = (d) => (d ? d.split("-").reverse().join("/") : "—");
const MAX = 40;

const SECOES = [
  { k: "priorizar", titulo: "Priorizar entroncamento", cor: "#1E9E4A", regra: "Construído, entroncamento pendente, gabinete OK ou sem informação.",
    cols: [["site", "SITE"], ["cid", "Cidade"], ["epo", "EPO"], ["gab", "Gabinete"], ["ep", "Entr. Plan", br], ["ofE", "Ofensor"]] },
  { k: "oport", titulo: "Oportunidades do mês", cor: "#C98A00", regra: "Construído, entroncamento pendente, gabinete ainda não OK com data no mês atual.",
    cols: [["site", "SITE"], ["cid", "Cidade"], ["epo", "EPO"], ["gab", "Gabinete"], ["gabData", "Data gabinete", br], ["ep", "Entr. Plan", br]] },
  { k: "meta", titulo: "OT com meta próxima", cor: "#2F6FDE", regra: "Etapa OT com meta no mês atual ou no próximo, entroncamento pendente ou construção não concluída.",
    cols: [["site", "SITE"], ["cid", "Cidade"], ["epo", "EPO"], ["meta", "Meta"], ["sc", "Constr."], ["se", "Entr."]] },
  { k: "otPend", titulo: "Fase de OT pendente construção", cor: "#18A89B", regra: "Etapa OT com construção ainda não concluída (sem cancelados).",
    cols: [["site", "SITE"], ["cid", "Cidade"], ["epo", "EPO"], ["sc", "Constr."], ["meta", "Meta"], ["cp", "Constr. Plan", br]] },
  { k: "naoConstruidos", titulo: "Não construídos com gabinete liberado", cor: "#8A52D6", regra: "Construção pendente (sem cancelados) com gabinete OK ou sem informação.",
    cols: [["site", "SITE"], ["cid", "Cidade"], ["epo", "EPO"], ["sc", "Constr."], ["gab", "Gabinete"], ["cp", "Constr. Plan", br]] },
];

function tabela(lista, cols) {
  const th = cols.map((c) => `<th style="text-align:left;padding:6px 8px;background:#f1f3f5;border-bottom:1px solid #d9dde1;font-size:12px;color:#444">${esc(c[1])}</th>`).join("");
  const tr = lista.slice(0, MAX).map((r) => `<tr>${cols.map((c) => `<td style="padding:5px 8px;border-bottom:1px solid #eceff1;font-size:12px;color:#222">${esc((c[2] ? c[2](r[c[0]]) : r[c[0]]) || "—")}</td>`).join("")}</tr>`).join("");
  const mais = lista.length > MAX ? `<div style="font-size:12px;color:#666;margin:6px 0 0">+ ${lista.length - MAX} site(s) no dashboard.</div>` : "";
  return `<table style="border-collapse:collapse;width:100%">${`<tr>${th}</tr>`}${tr}</table>${mais}`;
}

export function montarEmail({ analises, hojeStr, atualizadoEm, appUrl, teste }) {
  const dataBR = br(hojeStr);
  const resumo = SECOES.map((s) => `<tr><td style="padding:7px 10px;border-bottom:1px solid #eceff1;font-size:14px"><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:${s.cor};margin-right:8px"></span>${esc(s.titulo)}</td><td style="padding:7px 10px;border-bottom:1px solid #eceff1;font-size:16px;font-weight:700;text-align:right;color:${s.cor}">${analises[s.k].length}</td></tr>`).join("");
  const blocos = SECOES.filter((s) => analises[s.k].length > 0).map((s) => `
    <h3 style="margin:26px 0 2px;font-size:15px;color:${s.cor}">${esc(s.titulo)} (${analises[s.k].length})</h3>
    <div style="font-size:12px;color:#666;margin-bottom:8px">${esc(s.regra)}</div>${tabela(analises[s.k], s.cols)}`).join("");
  const dias = atualizadoEm ? Math.floor((Date.now() - new Date(atualizadoEm).getTime()) / 86400000) : null;
  const aviso = dias !== null && dias >= 3
    ? `<div style="background:#FFF4E5;border:1px solid #F0B66B;color:#7A4A00;padding:9px 12px;border-radius:6px;font-size:13px;margin:0 0 16px">A planilha publicada tem ${dias} dias. Peça ao master para publicar uma versão atualizada.</div>` : "";
  const html = `<div style="font-family:Arial,Helvetica,sans-serif;max-width:760px;margin:0 auto;color:#222">
    <div style="background:#E8343A;color:#fff;padding:14px 18px;border-radius:8px 8px 0 0"><div style="font-size:12px;opacity:.9">Construção &amp; Entroncamento · Projetos 5G</div><div style="font-size:19px;font-weight:700">Alertas do dia ${dataBR}${teste ? " (TESTE)" : ""}</div></div>
    <div style="border:1px solid #d9dde1;border-top:none;padding:16px 18px;border-radius:0 0 8px 8px">
      ${aviso}
      <div style="font-size:12px;color:#666;margin-bottom:8px">Base publicada em ${atualizadoEm ? new Date(atualizadoEm).toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" }) : "—"} · meta considerada: ${analises.metasJanela.join(" e ")}</div>
      <table style="border-collapse:collapse;width:100%">${resumo}</table>
      ${blocos || '<p style="font-size:14px;margin-top:20px">Nenhum caso nas análises hoje.</p>'}
      <p style="margin:28px 0 0"><a href="${esc(appUrl)}" style="background:#E8343A;color:#fff;text-decoration:none;padding:10px 18px;border-radius:6px;font-size:14px;font-weight:700">Abrir o dashboard</a></p>
      <p style="font-size:11px;color:#888;margin-top:18px">E-mail automático em dias úteis. Para sair da lista, peça ao master do dashboard.</p>
    </div></div>`;
  const assunto = `${teste ? "[TESTE] " : ""}Alertas 5G ${dataBR}: ${analises.priorizar.length} para priorizar entroncamento · ${analises.oport.length} oportunidades`;
  return { html, assunto };
}

export async function enviarResend({ para, assunto, html }) {
  const key = process.env.RESEND_API_KEY;
  const from = process.env.EMAIL_FROM || "Alertas 5G <onboarding@resend.dev>";
  if (!key) throw new Error("Variável RESEND_API_KEY não configurada na Vercel.");
  // Um e-mail por destinatário, assim ninguém vê o endereço dos outros.
  const falhas = [];
  for (const to of para) {
    const r = await fetch("https://api.resend.com/emails", {
      method: "POST",
      headers: { Authorization: `Bearer ${key}`, "Content-Type": "application/json" },
      body: JSON.stringify({ from, to: [to], subject: assunto, html }),
    });
    if (!r.ok) falhas.push(`${to}: ${r.status} ${(await r.text()).slice(0, 160)}`);
  }
  if (falhas.length) throw new Error(`Falha em ${falhas.length} de ${para.length}: ${falhas.join(" | ")}`);
}
