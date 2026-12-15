import { upstashGet, upstashSet } from "./_upstash.js";
import { calcularAnalises } from "./_analises.js";
import { montarEmail, enviarResend } from "./_email.js";
import { ehDiaUtil } from "./_feriados.js";

const CHAVE = "fibra5g:alertas";
const PADRAO = { ativo: false, destinatarios: [], feriadosExtras: [], ultimoEnvio: null };

export async function lerConfig() {
  const v = await upstashGet(CHAVE);
  if (!v) return { ...PADRAO };
  try { return { ...PADRAO, ...JSON.parse(v) }; } catch { return { ...PADRAO }; }
}

async function salvarUltimo(cfg, info) {
  await upstashSet(CHAVE, JSON.stringify({ ...cfg, ultimoEnvio: { ...info, quando: new Date().toISOString() } }));
}

// teste=true ignora ativo/dia útil/duplicidade. "apenas" limita o teste a um e-mail.
export async function executarEnvio({ hojeStr, teste = false, apenas = null }) {
  const cfg = await lerConfig();
  if (!teste) {
    if (!cfg.ativo) return { enviado: false, motivo: "alertas desativados" };
    const du = ehDiaUtil(hojeStr, cfg.feriadosExtras);
    if (!du.util) return { enviado: false, motivo: du.motivo };
    if (cfg.ultimoEnvio && cfg.ultimoEnvio.data === hojeStr && cfg.ultimoEnvio.ok) return { enviado: false, motivo: "já enviado hoje" };
  }
  const bruto = await upstashGet("fibra5g:data");
  if (!bruto) return { enviado: false, motivo: "nenhuma planilha publicada" };
  const dados = JSON.parse(bruto);
  const rows = (dados.atual && dados.atual.rows) || [];
  const analises = calcularAnalises(rows, hojeStr);
  const appUrl = process.env.APP_URL || "https://controle-5g-beta.vercel.app";
  const { html, assunto } = montarEmail({ analises, hojeStr, atualizadoEm: dados.atual && dados.atual.atualizadoEm, appUrl, teste });
  const email = apenas ? String(apenas).trim().toLowerCase() : null;
  const para = email ? [email] : cfg.destinatarios;
  if (!para.length) return { enviado: false, motivo: "nenhum destinatário cadastrado" };
  try {
    await enviarResend({ para, assunto, html });
    if (!teste) await salvarUltimo(cfg, { data: hojeStr, ok: true, destinatarios: para.length });
    return { enviado: true, destinatarios: para.length };
  } catch (e) {
    if (!teste) await salvarUltimo(cfg, { data: hojeStr, ok: false, erro: e.message.slice(0, 300) });
    throw e;
  }
}
