// Mesmas regras da aba "Análises" do dashboard, executadas no servidor.
const norm = (v) => String(v || "").toUpperCase().trim();
const metaChave = (ano, mesIdx) => String(ano % 100).padStart(2, "0") + "M" + String(mesIdx + 1).padStart(2, "0");

export function calcularAnalises(rows, hojeStr) {
  const ano = parseInt(hojeStr.slice(0, 4), 10);
  const mes = parseInt(hojeStr.slice(5, 7), 10) - 1;
  const proxAno = mes === 11 ? ano + 1 : ano;
  const proxMes = (mes + 1) % 12;
  const metasJanela = [metaChave(ano, mes), metaChave(proxAno, proxMes)];
  const mesAtual = hojeStr.slice(0, 7);

  const gabN = (r) => norm(r.gab);
  const semInfo = (r) => ["SEM INFO", "NÃO INFORMADO", ""].includes(gabN(r));
  const porData = (campo) => (a, b) => (a[campo] || "9999").localeCompare(b[campo] || "9999") || String(a.site).localeCompare(String(b.site));

  const construidoPend = rows.filter((r) => r.sc === "CONSTRUÍDO" && r.se === "PENDENTE");
  const priorizar = construidoPend.filter((r) => gabN(r) === "GABINETE OK" || semInfo(r)).sort(porData("ep"));
  const naoOk = construidoPend.filter((r) => gabN(r) !== "GABINETE OK" && r.gabData);
  const oport = naoOk.filter((r) => r.gabData.slice(0, 7) === mesAtual).sort(porData("gabData"));
  const meta = rows.filter((r) =>
    r.sc !== "CANCELADO" && r.se !== "CANCELADO" &&
    (r.se === "PENDENTE" || r.sc !== "CONSTRUÍDO") &&
    norm(r.etapa) === "OT" && metasJanela.includes(norm(r.meta))
  ).sort((a, b) => String(a.meta).localeCompare(String(b.meta)) || String(a.site).localeCompare(String(b.site)));
  const otPend = rows.filter((r) => norm(r.etapa) === "OT" && r.sc !== "CONSTRUÍDO" && r.sc !== "CANCELADO" && r.se !== "CANCELADO")
    .sort((a, b) => String(a.meta || "9999").localeCompare(String(b.meta || "9999")) || (a.cp || "9999").localeCompare(b.cp || "9999") || String(a.site).localeCompare(String(b.site)));
  const naoConstruidos = rows.filter((r) => r.sc !== "CONSTRUÍDO" && r.sc !== "CANCELADO" && r.se !== "CANCELADO" && (gabN(r) === "GABINETE OK" || semInfo(r)))
    .sort((a, b) => String(a.sc).localeCompare(String(b.sc)) || (a.cp || "9999").localeCompare(b.cp || "9999") || String(a.site).localeCompare(String(b.site)));

  // Resumo do mês atual (mesmas contas das abas "Construção · Mês" e "Entroncamento · Mês").
  const resumoMes = (planKey, statusKey, statusOk) => {
    const doMes = rows.filter((r) => r[planKey] && r[planKey].slice(0, 7) === mesAtual);
    const cont = {};
    doMes.forEach((r) => { const k = r[statusKey] || "Sem status"; cont[k] = (cont[k] || 0) + 1; });
    const status = Object.entries(cont).sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
    const concluidos = doMes.filter((r) => r[statusKey] === statusOk).length;
    return { total: doMes.length, concluidos, pendentes: doMes.length - concluidos, status };
  };
  const MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
  const mesResumo = {
    rotulo: MESES[mes] + "/" + ano,
    construcao: resumoMes("cp", "sc", "CONSTRUÍDO"),
    entroncamento: resumoMes("ep", "se", "ENTRONCADO"),
  };

  return { metasJanela, priorizar, oport, meta, otPend, naoConstruidos, mesResumo };
}
