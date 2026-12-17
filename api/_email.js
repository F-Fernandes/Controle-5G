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

const COR_CONSTR = { "CONSTRUÍDO": "#1E9E4A", "CANCELADO": "#E8343A", "ANÁLISE PROJETO": "#2F6FDE", "ATUANDO": "#E69A00", "PENDENTE PROJETO": "#8A9199", "PARALISADO": "#8F1D22" };
const COR_ENTR = { "ENTRONCADO": "#1E9E4A", "PENDENTE": "#E69A00", "CANCELADO": "#E8343A" };

function cartaoMes(titulo, rotulo, d, cores) {
  const max = Math.max(1, ...d.status.map((s) => s[1]));
  const pct = d.total ? Math.round((d.concluidos / d.total) * 100) : 0;
  const num = (v, label, cor) => `<td style="text-align:center;padding:2px 4px"><div style="font-size:22px;font-weight:700;color:${cor}">${v}</div><div style="font-size:11px;color:#666">${label}</div></td>`;
  const barras = d.status.length ? d.status.map(([nome, n]) => {
    const w = Math.max(3, Math.round((n / max) * 100));
    return `<tr><td colspan="3" style="padding:6px 0 0;font-size:11px;color:#555">${esc(nome)}</td></tr>
      <tr><td style="width:100%;padding:0"><div style="background:#eceff1;border-radius:3px"><div style="width:${w}%;background:${cores[nome] || "#8A9199"};height:13px;border-radius:3px"></div></div></td><td style="padding:0 0 0 8px;font-size:12px;font-weight:700;color:#222;text-align:right;white-space:nowrap">${n}</td><td></td></tr>`;
  }).join("") : '<tr><td colspan="3" style="font-size:12px;color:#888;padding-top:8px">Nenhum site planejado neste mês.</td></tr>';
  return `<div style="border:1px solid #d9dde1;border-radius:8px;padding:12px 14px;background:#fafbfc">
    <div style="font-size:13px;font-weight:700;color:#222;margin-bottom:8px">${esc(titulo)} · ${esc(rotulo)}</div>
    <table style="border-collapse:collapse;width:100%;margin-bottom:4px"><tr>${num(d.total, "Planejados", "#222")}${num(d.concluidos, `Concluídos (${pct}%)`, "#1E9E4A")}${num(d.pendentes, "Pendentes", "#E8343A")}</tr></table>
    <table style="border-collapse:collapse;width:100%">${barras}</table></div>`;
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
      <style>@media only screen and (max-width:520px){.col-mes{display:block!important;width:100%!important;padding:0 0 10px 0!important}}</style>
      <div style="font-size:14px;font-weight:700;margin:4px 0 8px;color:#222">Andamento do mês</div>
      <table style="border-collapse:collapse;width:100%;margin-bottom:6px"><tr>
        <td class="col-mes" style="width:50%;vertical-align:top;padding:0 5px 0 0">${cartaoMes("Construção", analises.mesResumo.rotulo, analises.mesResumo.construcao, COR_CONSTR)}</td>
        <td class="col-mes" style="width:50%;vertical-align:top;padding:0 0 0 5px">${cartaoMes("Entroncamento", analises.mesResumo.rotulo, analises.mesResumo.entroncamento, COR_ENTR)}</td>
      </tr></table>
      <div style="font-size:14px;font-weight:700;margin:20px 0 6px;color:#222">Oportunidades</div>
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

/* ---------- E-mail semanal e alerta imediato ---------- */

function moldura({ titulo, sub, corpo, appUrl, rodape }) {
  return `<div style="font-family:Arial,Helvetica,sans-serif;max-width:760px;margin:0 auto;color:#222">
    <div style="background:#E8343A;color:#fff;padding:14px 18px;border-radius:8px 8px 0 0"><div style="font-size:12px;opacity:.9">Construção &amp; Entroncamento · Projetos 5G</div><div style="font-size:19px;font-weight:700">${titulo}</div></div>
    <div style="border:1px solid #d9dde1;border-top:none;padding:16px 18px;border-radius:0 0 8px 8px">
      <div style="font-size:12px;color:#666;margin-bottom:10px">${sub}</div>
      ${corpo}
      <p style="margin:28px 0 0"><a href="${esc(appUrl)}" style="background:#E8343A;color:#fff;text-decoration:none;padding:10px 18px;border-radius:6px;font-size:14px;font-weight:700">Abrir o dashboard</a></p>
      <p style="font-size:11px;color:#888;margin-top:18px">${rodape} Para sair da lista, peça ao master do dashboard.</p>
    </div></div>`;
}

function numero(v, label, cor) {
  return `<td style="text-align:center;padding:8px 4px;border:1px solid #d9dde1;border-radius:8px;background:#fafbfc"><div style="font-size:26px;font-weight:700;color:${cor}">${v}</div><div style="font-size:11px;color:#666">${label}</div></td>`;
}

export function montarSemanal({ analises, semana, hojeStr, atualizadoEm, appUrl, teste }) {
  const m = analises.mesResumo;
  const colunas = (campoData, rotulo) => [["site", "SITE"], ["cid", "Cidade"], ["epo", "EPO"], [campoData, rotulo, br]];
  const lista = (titulo, cor, arr, cols) => arr.length
    ? `<h3 style="margin:22px 0 6px;font-size:15px;color:${cor}">${esc(titulo)} (${arr.length})</h3>${tabela(arr, cols)}`
    : `<h3 style="margin:22px 0 4px;font-size:15px;color:${cor}">${esc(titulo)} (0)</h3><div style="font-size:12px;color:#888">Nenhum site no período.</div>`;
  const prazos = `<table style="border-collapse:separate;border-spacing:6px;width:100%"><tr>
    ${numero(analises.constrVenc.length, "Construção vencida", analises.constrVenc.length ? "#E8343A" : "#1E9E4A")}
    ${numero(analises.entrVenc.length, "Entroncamento vencido", analises.entrVenc.length ? "#E8343A" : "#1E9E4A")}
    ${numero(analises.constrHoje.length + analises.entrHoje.length, "Vencem hoje", analises.constrHoje.length + analises.entrHoje.length ? "#E69A00" : "#1E9E4A")}
  </tr></table>`;
  const resumo = SECOES.map((s) => `<tr><td style="padding:6px 10px;border-bottom:1px solid #eceff1;font-size:14px"><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:${s.cor};margin-right:8px"></span>${esc(s.titulo)}</td><td style="padding:6px 10px;border-bottom:1px solid #eceff1;font-size:16px;font-weight:700;text-align:right;color:${s.cor}">${analises[s.k].length}</td></tr>`).join("");
  const corpo = `
    <style>@media only screen and (max-width:520px){.col-mes{display:block!important;width:100%!important;padding:0 0 10px 0!important}}</style>
    <div style="font-size:14px;font-weight:700;margin:4px 0 6px;color:#222">Semana que passou</div>
    <table style="border-collapse:separate;border-spacing:6px;width:100%"><tr>
      ${numero(semana.construidos.length, "Construídos na semana", "#1E9E4A")}
      ${numero(semana.entroncados.length, "Entroncados na semana", "#2F6FDE")}
    </tr></table>
    <div style="font-size:14px;font-weight:700;margin:18px 0 6px;color:#222">Prazos</div>${prazos}
    <div style="font-size:14px;font-weight:700;margin:18px 0 8px;color:#222">Andamento do mês</div>
    <table style="border-collapse:collapse;width:100%"><tr>
      <td class="col-mes" style="width:50%;vertical-align:top;padding:0 5px 0 0">${cartaoMes("Construção", m.rotulo, m.construcao, COR_CONSTR)}</td>
      <td class="col-mes" style="width:50%;vertical-align:top;padding:0 0 0 5px">${cartaoMes("Entroncamento", m.rotulo, m.entroncamento, COR_ENTR)}</td>
    </tr></table>
    <div style="font-size:14px;font-weight:700;margin:20px 0 6px;color:#222">Oportunidades</div>
    <table style="border-collapse:collapse;width:100%">${resumo}</table>
    ${lista("Construídos na semana", "#1E9E4A", semana.construidos, colunas("cr", "Construção real"))}
    ${lista("Entroncados na semana", "#2F6FDE", semana.entroncados, colunas("er", "Entroncamento real"))}`;
  const html = moldura({
    titulo: `Resumo semanal · ${br(semana.ini)} a ${br(semana.fim)}${teste ? " (TESTE)" : ""}`,
    sub: `Base publicada em ${atualizadoEm ? new Date(atualizadoEm).toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" }) : "—"}`,
    corpo, appUrl, rodape: "E-mail automático toda segunda-feira.",
  });
  const assunto = `${teste ? "[TESTE] " : ""}Resumo semanal 5G: ${semana.construidos.length} construídos · ${semana.entroncados.length} entroncados na semana`;
  return { html, assunto };
}

export function montarImediato({ novos, hojeStr, atualizadoEm, appUrl, teste }) {
  const defs = [
    { k: "priorizar", titulo: "Novos para priorizar entroncamento", cor: "#1E9E4A", cols: SECOES[0].cols },
    { k: "oport", titulo: "Novas oportunidades do mês", cor: "#C98A00", cols: SECOES[1].cols },
    { k: "constrVenc", titulo: "Construção que venceu", cor: "#E8343A", cols: [["site", "SITE"], ["cid", "Cidade"], ["epo", "EPO"], ["sc", "Constr."], ["cp", "Constr. Plan", br]] },
    { k: "entrVenc", titulo: "Entroncamento que venceu", cor: "#E8343A", cols: [["site", "SITE"], ["cid", "Cidade"], ["epo", "EPO"], ["se", "Entr."], ["ep", "Entr. Plan", br]] },
  ];
  const total = defs.reduce((n, d) => n + novos[d.k].length, 0);
  const resumo = defs.filter((d) => novos[d.k].length).map((d) => `<span style="display:inline-block;margin:0 14px 6px 0;font-size:14px"><b style="color:${d.cor};font-size:18px">${novos[d.k].length}</b> ${esc(d.titulo.toLowerCase())}</span>`).join("");
  const blocos = defs.filter((d) => novos[d.k].length).map((d) => `<h3 style="margin:22px 0 6px;font-size:15px;color:${d.cor}">${esc(d.titulo)} (${novos[d.k].length})</h3>${tabela(novos[d.k], d.cols)}`).join("");
  const corpo = total
    ? `<div style="margin-bottom:4px">${resumo}</div>${blocos}`
    : '<p style="font-size:14px">Sem novidades em relação à publicação anterior (e-mail de teste).</p>';
  const html = moldura({
    titulo: `Planilha atualizada · ${total} novidade(s)${teste ? " (TESTE)" : ""}`,
    sub: `Nova base publicada em ${atualizadoEm ? new Date(atualizadoEm).toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" }) : "—"}. Só aparecem casos que NÃO existiam na publicação anterior.`,
    corpo, appUrl, rodape: "Alerta enviado quando uma planilha nova é publicada.",
  });
  const assunto = `${teste ? "[TESTE] " : ""}Alerta 5G: ${novos.priorizar.length} para priorizar · ${novos.constrVenc.length + novos.entrVenc.length} prazos vencidos`;
  return { html, assunto, total };
}
