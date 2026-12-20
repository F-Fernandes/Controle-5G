import { upstashGet, upstashSet } from "./_upstash.js";
import { hojeSaoPaulo } from "./_feriados.js";
import { executarEnvio, executarSemanal, testarImediato, lerConfig } from "./_envio.js";
import { sincronizarDrive } from "./_publicar.js";
import { baixarPlanilha } from "./_planilha.js";

const CHAVE_TESTE = "fibra5g:alertas:ultimoTeste";
const emailOk = (e) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e);
const limpar = (lista) => [...new Set((Array.isArray(lista) ? lista : []).map((e) => String(e).trim().toLowerCase()).filter(emailOk))];

export default async function handler(req, res) {
  try {
    if (req.method === "GET") {
      res.status(200).json({ value: JSON.stringify(await lerConfig()) });
      return;
    }
    if (req.method === "POST") {
      const body = typeof req.body === "string" ? JSON.parse(req.body) : req.body;
      if (body && body.acao) {
        const ultimo = Number(await upstashGet(CHAVE_TESTE)) || 0;
        if (Date.now() - ultimo < 20000) { res.status(429).json({ erro: "Aguarde alguns segundos entre as ações." }); return; }
        await upstashSet(CHAVE_TESTE, String(Date.now()));
        const hojeStr = hojeSaoPaulo();
        if (body.acao === "teste") {
          const tipo = body.tipo || "diario";
          const r = tipo === "semanal" ? await executarSemanal({ teste: true, hojeStr, apenas: body.para })
            : tipo === "imediato" ? await testarImediato({ hojeStr, apenas: body.para })
            : await executarEnvio({ teste: true, hojeStr, apenas: body.para });
          res.status(200).json(r);
          return;
        }
        if (body.acao === "drive-testar") {
          const cfg = await lerConfig();
          const url = String(body.url || cfg.drive.url || "");
          const rows = await baixarPlanilha(url, String(body.aba !== undefined ? body.aba : cfg.drive.aba || "").trim());
          res.status(200).json({ ok: true, sites: rows.length });
          return;
        }
        if (body.acao === "drive-sincronizar") {
          res.status(200).json(await sincronizarDrive({ manual: true }));
          return;
        }
        res.status(400).json({ erro: "Ação desconhecida." });
        return;
      }
      const valor = body && body.value;
      if (typeof valor !== "string") { res.status(400).json({ erro: "Campo 'value' (string) é obrigatório." }); return; }
      const c = JSON.parse(valor);
      const feriados = (Array.isArray(c.feriadosExtras) ? c.feriadosExtras : []).filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d));
      const atual = await lerConfig();
      const url = String((c.drive && c.drive.url) || "").trim();
      if (url && !/^https:\/\//i.test(url)) { res.status(400).json({ erro: "O link do OneDrive deve começar com https://" }); return; }
      await upstashSet("fibra5g:alertas", JSON.stringify({
        ...atual,
        ativo: !!c.ativo, destinatarios: limpar(c.destinatarios),
        semanalAtivo: !!c.semanalAtivo, destinatariosSemanal: limpar(c.destinatariosSemanal),
        imediatoAtivo: !!c.imediatoAtivo, destinatariosImediato: limpar(c.destinatariosImediato),
        feriadosExtras: [...new Set(feriados)],
        drive: { ...atual.drive, ativo: !!(c.drive && c.drive.ativo), url, aba: String((c.drive && c.drive.aba) || "").trim().slice(0, 80) },
      }));
      res.status(200).json({ ok: true });
      return;
    }
    res.status(405).json({ erro: "Método não suportado." });
  } catch (e) {
    res.status(500).json({ erro: e.message });
  }
}
