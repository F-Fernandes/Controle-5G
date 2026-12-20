import { upstashGet, upstashSet } from "./_upstash.js";
import { hojeSaoPaulo } from "./_feriados.js";
import { alertaImediato, lerConfig, salvarCampo } from "./_envio.js";
import { baixarPlanilha } from "./_planilha.js";

const CHAVE_DADOS = "fibra5g:data";

// Chamado depois que uma planilha nova foi gravada (upload do master ou leitura do OneDrive).
export async function dispararAlertaImediato(velhoBruto, novoBruto) {
  try {
    const velho = velhoBruto ? JSON.parse(velhoBruto) : null;
    const novo = JSON.parse(novoBruto);
    const velhas = velho && velho.atual && velho.atual.rows;
    if (!velhas || !novo.atual || !novo.atual.rows) return { enviado: false, motivo: "sem base anterior" };
    return await alertaImediato({ velhas, novas: novo.atual.rows, hojeStr: hojeSaoPaulo(), atualizadoEm: novo.atual.atualizadoEm });
  } catch (e) {
    return { enviado: false, erro: String(e.message || e).slice(0, 200) };
  }
}

// Publica as linhas lidas do OneDrive, do mesmo jeito que o botão do master: a base atual vira "anterior".
export async function publicarRows(rows) {
  const bruto = await upstashGet(CHAVE_DADOS);
  const velho = bruto ? JSON.parse(bruto) : null;
  const velhasRows = (velho && velho.atual && velho.atual.rows) || [];
  if (velhasRows.length && JSON.stringify(velhasRows) === JSON.stringify(rows)) return { mudou: false };
  const payload = { atual: { rows, atualizadoEm: Date.now() }, anterior: velho && velho.atual ? velho.atual : undefined };
  const novoBruto = JSON.stringify(payload);
  await upstashSet(CHAVE_DADOS, novoBruto);
  const alerta = await dispararAlertaImediato(bruto, novoBruto);
  return { mudou: true, alerta };
}

// Lê a planilha do link do OneDrive/SharePoint e publica se mudou. "manual" ignora o interruptor ligado/desligado.
export async function sincronizarDrive({ manual = false } = {}) {
  const cfg = await lerConfig();
  const d = cfg.drive || {};
  if (!manual && !(d.ativo && d.url)) return { sincronizado: false, motivo: "leitura automática desligada" };
  if (!d.url) return { sincronizado: false, motivo: "nenhum link cadastrado" };
  try {
    const rows = await baixarPlanilha(d.url, d.aba);
    const r = await publicarRows(rows);
    const info = { quando: new Date().toISOString(), ok: true, sites: rows.length, mudou: r.mudou, alerta: r.alerta ? (r.alerta.enviado ? "enviado" : r.alerta.motivo || r.alerta.erro || "") : "" };
    await salvarCampo("drive", { ...d, ultimaSync: info });
    return { sincronizado: true, ...info };
  } catch (e) {
    await salvarCampo("drive", { ...d, ultimaSync: { quando: new Date().toISOString(), ok: false, erro: String(e.message || e).slice(0, 300) } });
    throw e;
  }
}
