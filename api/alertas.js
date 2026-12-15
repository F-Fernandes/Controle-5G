import { upstashGet, upstashSet } from "./_upstash.js";
import { hojeSaoPaulo } from "./_feriados.js";
import { executarEnvio, lerConfig } from "./_envio.js";

const CHAVE_TESTE = "fibra5g:alertas:ultimoTeste";

export default async function handler(req, res) {
  try {
    if (req.method === "GET") {
      res.status(200).json({ value: JSON.stringify(await lerConfig()) });
      return;
    }
    if (req.method === "POST") {
      const body = typeof req.body === "string" ? JSON.parse(req.body) : req.body;
      if (body && body.acao === "teste") {
        const ultimo = Number(await upstashGet(CHAVE_TESTE)) || 0;
        if (Date.now() - ultimo < 60000) { res.status(429).json({ erro: "Aguarde 1 minuto entre testes." }); return; }
        await upstashSet(CHAVE_TESTE, String(Date.now()));
        const r = await executarEnvio({ teste: true, hojeStr: hojeSaoPaulo(), apenas: body.para });
        res.status(200).json(r);
        return;
      }
      const valor = body && body.value;
      if (typeof valor !== "string") { res.status(400).json({ erro: "Campo 'value' (string) é obrigatório." }); return; }
      const c = JSON.parse(valor);
      const emails = (Array.isArray(c.destinatarios) ? c.destinatarios : []).map((e) => String(e).trim().toLowerCase()).filter((e) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e));
      const feriados = (Array.isArray(c.feriadosExtras) ? c.feriadosExtras : []).filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d));
      const atual = await lerConfig();
      await upstashSet("fibra5g:alertas", JSON.stringify({ ...atual, ativo: !!c.ativo, destinatarios: [...new Set(emails)], feriadosExtras: [...new Set(feriados)] }));
      res.status(200).json({ ok: true });
      return;
    }
    res.status(405).json({ erro: "Método não suportado." });
  } catch (e) {
    res.status(500).json({ erro: e.message });
  }
}
