import { upstashGet, upstashSet } from "./_upstash.js";
import { calcularAnalises, calcularSemana } from "./_analises.js";
import { montarEmail, montarSemanal, montarImediato, enviarResend } from "./_email.js";
import { ehDiaUtil } from "./_feriados.js";

const CHAVE = "fibra5g:alertas";
const PADRAO = {
  ativo: false, destinatarios: [],                    // e-mail diário
  semanalAtivo: false, destinatariosSemanal: [],      // resumo de segunda-feira
  imediatoAtivo: false, destinatariosImediato: [],    // ao publicar planilha nova
  feriadosExtras: [], ultimoEnvio: null, ultimoSemanal: null, ultimoImediato: null,
  drive: { ativo: false, url: "", ultimaSync: null },
};

export async function lerConfig() {
  const v = await upstashGet(CHAVE);
  if (!v) return { ...PADRAO, drive: { ...PADRAO.drive } };
  try {
    const c = JSON.parse(v);
    return { ...PADRAO, ...c, drive: { ...PADRAO.drive, ...(c.drive || {}) } };
  } catch { return { ...PADRAO, drive: { ...PADRAO.drive } }; }
}

// Sempre relê a configuração antes de gravar, para não apagar mudanças feitas no painel enquanto o envio rodava.
export async function salvarCampo(campo, valor) {
  const cfg = await lerConfig();
  await upstashSet(CHAVE, JSON.stringify({ ...cfg, [campo]: valor }));
}

async function lerBase() {
  const bruto = await upstashGet("fibra5g:data");
  if (!bruto) return null;
  return JSON.parse(bruto);
}

const appUrl = () => process.env.APP_URL || "https://controle-5g-beta.vercel.app";
const um = (apenas) => (apenas ? [String(apenas).trim().toLowerCase()] : null);

async function enviarRegistrando({ campo, cfg, para, assunto, html, hojeStr, teste, extra = {} }) {
  try {
    await enviarResend({ para, assunto, html });
    if (!teste) await salvarCampo(campo, { data: hojeStr, ok: true, destinatarios: para.length, quando: new Date().toISOString(), ...extra });
    return { enviado: true, destinatarios: para.length };
  } catch (e) {
    if (!teste) await salvarCampo(campo, { data: hojeStr, ok: false, erro: e.message.slice(0, 300), quando: new Date().toISOString() });
    throw e;
  }
}

// ---- E-mail diário. teste=true ignora ativo/dia útil/duplicidade. "apenas" limita o teste a um e-mail.
export async function executarEnvio({ hojeStr, teste = false, apenas = null }) {
  const cfg = await lerConfig();
  if (!teste) {
    if (!cfg.ativo) return { enviado: false, motivo: "alertas desativados" };
    const du = ehDiaUtil(hojeStr, cfg.feriadosExtras);
    if (!du.util) return { enviado: false, motivo: du.motivo };
    if (cfg.ultimoEnvio && cfg.ultimoEnvio.data === hojeStr && cfg.ultimoEnvio.ok) return { enviado: false, motivo: "já enviado hoje" };
  }
  const dados = await lerBase();
  if (!dados) return { enviado: false, motivo: "nenhuma planilha publicada" };
  const analises = calcularAnalises((dados.atual && dados.atual.rows) || [], hojeStr);
  const { html, assunto } = montarEmail({ analises, hojeStr, atualizadoEm: dados.atual && dados.atual.atualizadoEm, appUrl: appUrl(), teste });
  const para = um(apenas) || cfg.destinatarios;
  if (!para.length) return { enviado: false, motivo: "nenhum destinatário cadastrado" };
  return enviarRegistrando({ campo: "ultimoEnvio", cfg, para, assunto, html, hojeStr, teste });
}

// ---- Resumo semanal (segunda-feira).
export async function executarSemanal({ hojeStr, teste = false, apenas = null }) {
  const cfg = await lerConfig();
  if (!teste) {
    if (!cfg.semanalAtivo) return { enviado: false, motivo: "resumo semanal desativado" };
    if (new Date(hojeStr + "T12:00:00Z").getUTCDay() !== 1) return { enviado: false, motivo: "não é segunda-feira" };
    const du = ehDiaUtil(hojeStr, cfg.feriadosExtras);
    if (!du.util) return { enviado: false, motivo: du.motivo };
    if (cfg.ultimoSemanal && cfg.ultimoSemanal.data === hojeStr && cfg.ultimoSemanal.ok) return { enviado: false, motivo: "já enviado hoje" };
  }
  const dados = await lerBase();
  if (!dados) return { enviado: false, motivo: "nenhuma planilha publicada" };
  const rows = (dados.atual && dados.atual.rows) || [];
  const { html, assunto } = montarSemanal({ analises: calcularAnalises(rows, hojeStr), semana: calcularSemana(rows, hojeStr), hojeStr, atualizadoEm: dados.atual && dados.atual.atualizadoEm, appUrl: appUrl(), teste });
  const para = um(apenas) || cfg.destinatariosSemanal;
  if (!para.length) return { enviado: false, motivo: "nenhum destinatário cadastrado no resumo semanal" };
  return enviarRegistrando({ campo: "ultimoSemanal", cfg, para, assunto, html, hojeStr, teste });
}

// ---- Alerta imediato: compara a base nova com a anterior e avisa só do que é novidade.
export async function alertaImediato({ velhas, novas, hojeStr, atualizadoEm, teste = false, apenas = null }) {
  const cfg = await lerConfig();
  if (!teste && !cfg.imediatoAtivo) return { enviado: false, motivo: "alerta imediato desativado" };
  if (!velhas || !velhas.length) return { enviado: false, motivo: "primeira publicação, nada para comparar" };
  const A0 = calcularAnalises(velhas, hojeStr);
  const A1 = calcularAnalises(novas, hojeStr);
  const novos = {};
  ["priorizar", "oport", "constrVenc", "entrVenc"].forEach((k) => {
    const antes = new Set(A0[k].map((r) => r.site));
    novos[k] = A1[k].filter((r) => !antes.has(r.site));
  });
  const { html, assunto, total } = montarImediato({ novos, hojeStr, atualizadoEm, appUrl: appUrl(), teste });
  if (!total && !teste) return { enviado: false, motivo: "sem novidades" };
  const para = um(apenas) || cfg.destinatariosImediato;
  if (!para.length) return { enviado: false, motivo: "nenhum destinatário cadastrado no alerta imediato" };
  return enviarRegistrando({ campo: "ultimoImediato", cfg, para, assunto, html, hojeStr, teste, extra: { novidades: total } });
}

// Teste do alerta imediato usando a base atual x anterior já publicadas.
export async function testarImediato({ hojeStr, apenas }) {
  const dados = await lerBase();
  if (!dados || !dados.atual) return { enviado: false, motivo: "nenhuma planilha publicada" };
  const velhas = dados.anterior && dados.anterior.rows;
  if (!velhas || !velhas.length) return { enviado: false, motivo: "ainda não há uma publicação anterior para comparar" };
  return alertaImediato({ velhas, novas: dados.atual.rows, hojeStr, atualizadoEm: dados.atual.atualizadoEm, teste: true, apenas });
}
