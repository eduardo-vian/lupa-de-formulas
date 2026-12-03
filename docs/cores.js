/* global Excel, Enderecos */
"use strict";

// Cores na planilha. São regras de formatação condicional marcadas com o nome da Lupa: não mexem
// na formatação da pessoa e saem inteiras ao limpar. Temporárias somem ao fechar a janela;
// "mantidas" (Alt+X) ficam até "Remover cores"; "Fixar cores" vira preenchimento de verdade.
// O mapa de fórmulas tem marca própria: fica até ser desligado, mesmo depois de salvar e reabrir.
const LupaCores = (() => {
  const MARCA = "lupa-de-formulas";
  const TEMPORARIA = `=N("${MARCA}")=0`; // sempre VERDADEIRO; o texto identifica a regra
  const MANTIDA = `=N("${MARCA}:mantida")=0`;
  const MAPA = `=N("${MARCA}:mapa")=0`;
  const AREAS_POR_REGRA = 100;
  const folhasPintadas = new Set();

  // grupos: [{ folha, rets: [{ r1, c1, r2, c2 }], cor }]
  // As cores de exploração vão para o topo da prioridade, por cima do mapa.
  async function pintar(grupos, { mapa = false } = {}) {
    const comCelulas = grupos.filter((g) => g.rets.length);
    if (!comCelulas.length) return;
    await Excel.run(async (context) => {
      for (const { folha, rets, cor } of comCelulas) {
        const aba = context.workbook.worksheets.getItem(folha);
        for (let i = 0; i < rets.length; i += AREAS_POR_REGRA) {
          const endereco = rets.slice(i, i + AREAS_POR_REGRA).map(Enderecos.formatarRef).join(",");
          const regra = aba.getRanges(endereco).conditionalFormats.add(Excel.ConditionalFormatType.custom);
          regra.custom.rule.formula = mapa ? MAPA : TEMPORARIA;
          regra.custom.format.fill.color = cor;
          if (!mapa) regra.priority = 0;
        }
        if (!mapa) folhasPintadas.add(folha);
      }
      await context.sync();
    });
  }

  // Regras da Lupa nas abas pedidas: todas (true), só as pintadas nesta sessão (false) ou uma
  // lista de nomes de abas. Cada item vem com a aba: { regra, folha }.
  async function regrasComAba(context, quais) {
    const abas = context.workbook.worksheets;
    abas.load("items/name");
    await context.sync();
    const lista = Array.isArray(quais) ? new Set(quais.map((n) => n.toUpperCase())) : null;
    const escolhidas = abas.items.filter((a) =>
      (lista ? lista.has(a.name.toUpperCase()) : quais === true || folhasPintadas.has(a.name)));
    const colecoes = escolhidas.map((a) => {
      const c = a.getRange().conditionalFormats;
      c.load("items/type");
      return { folha: a.name, c };
    });
    await context.sync();
    const personalizadas = [];
    for (const { folha, c } of colecoes) {
      for (const regra of c.items) {
        if (regra.type !== "Custom") continue;
        regra.custom.rule.load("formula");
        personalizadas.push({ regra, folha });
      }
    }
    await context.sync();
    return personalizadas.filter(({ regra }) => (regra.custom.rule.formula || "").includes(MARCA));
  }

  const regrasDaLupa = async (context, quais) => (await regrasComAba(context, quais)).map((x) => x.regra);
  const ehMantida = (regra) => regra.custom.rule.formula.includes(`${MARCA}:mantida`);
  const ehMapa = (regra) => regra.custom.rule.formula.includes(`${MARCA}:mapa`);

  // Sem "todas": tira só as temporárias das abas pintadas nesta sessão (o mapa fica).
  async function limpar({ todas = false } = {}) {
    await Excel.run(async (context) => {
      const regras = await regrasDaLupa(context, todas);
      for (const regra of regras) if (todas || (!ehMantida(regra) && !ehMapa(regra))) regra.delete();
      await context.sync();
    });
    if (todas) folhasPintadas.clear();
  }

  async function manter() {
    await Excel.run(async (context) => {
      const regras = await regrasDaLupa(context, false);
      for (const regra of regras) if (!ehMantida(regra) && !ehMapa(regra)) regra.custom.rule.formula = MANTIDA;
      await context.sync();
    });
  }

  // Abas (entre as pedidas: lista de nomes ou todas) que têm mapa de fórmulas.
  async function abasComMapa(folhas = true) {
    return Excel.run(async (context) => {
      const regras = await regrasComAba(context, folhas);
      return [...new Set(regras.filter((x) => ehMapa(x.regra)).map((x) => x.folha))];
    });
  }

  // Tira o mapa das abas pedidas (lista de nomes ou todas).
  async function limparMapa(folhas = true) {
    await Excel.run(async (context) => {
      const regras = await regrasDaLupa(context, folhas);
      for (const regra of regras) if (ehMapa(regra)) regra.delete();
      await context.sync();
    });
  }

  // Troca as regras da Lupa por preenchimento normal das células (passa a fazer parte do arquivo).
  async function fixar() {
    await Excel.run(async (context) => {
      const regras = await regrasDaLupa(context, true);
      for (const regra of regras) regra.custom.format.fill.load("color");
      await context.sync();
      for (const regra of regras) {
        regra.getRanges().format.fill.color = regra.custom.format.fill.color;
        regra.delete();
      }
      await context.sync();
    });
    folhasPintadas.clear();
  }

  return { pintar, limpar, manter, fixar, abasComMapa, limparMapa };
})();
