/* global Office, Excel, Enderecos, Mapa, LupaCores, LupaExcel */
"use strict";

// Mapa de fórmulas no Excel: lê as abas, classifica com o Mapa e pinta com regras marcadas.
// As opções (análise das únicas e cores de cada categoria) ficam guardadas neste computador.
const LupaMapa = (() => {
  const LIMITE_CELULAS = 2000000; // células usadas numa aba
  const CELULAS_POR_LEITURA = 50000;
  const MAX_DERRAMAMENTOS = 20000; // fórmulas conferidas como possível matriz dinâmica
  const CHAVE = "lupa.mapa.opcoes";
  const CATEGORIAS_UNICAS = ["unica", "externa", "outraAba", "semRef"];
  const VALIDADE_CACHE = 15000; // ms em que as únicas lidas servem para pular de uma a outra
  let cacheUnicas = null;

  function opcoes() {
    const padrao = { analisarUnicas: true, cores: {} };
    try {
      return { ...padrao, ...JSON.parse(localStorage.getItem(CHAVE) || "{}") };
    } catch (e) {
      return padrao;
    }
  }

  function salvarOpcoes(novas) {
    localStorage.setItem(CHAVE, JSON.stringify({ ...opcoes(), ...novas }));
  }

  const corDe = (cat, cores) => (cat.id in cores ? cores[cat.id] : cat.cor);

  // Ctrl+Shift+M: liga o mapa na aba ativa, ou desliga se ela já tiver um.
  async function alternar() {
    const aba = await abaAtiva();
    if ((await LupaCores.abasComMapa([aba])).length) {
      await LupaCores.limparMapa([aba]);
      return { ligado: false, abas: [aba] };
    }
    return aplicar([aba]);
  }

  async function aplicarEmTodas() {
    return aplicar(await abasVisiveis());
  }

  async function remover({ todas = false } = {}) {
    const abas = todas ? true : [await abaAtiva()];
    await LupaCores.limparMapa(abas);
    return { ligado: false, abas: todas ? [] : abas };
  }

  async function aplicar(abas) {
    const { analisarUnicas, cores } = opcoes();
    await LupaCores.limparMapa(abas);
    const resumo = { ligado: true, abas: [], totais: {}, formulas: 0 };
    for (const cat of Mapa.CATEGORIAS) resumo.totais[cat.id] = 0;
    for (const nome of abas) {
      const dados = await ler(nome);
      if (!dados) continue;
      const resultado = Mapa.classificar(dados, { analisarUnicas });
      await LupaCores.pintar(Mapa.grupos(nome, resultado, cores), { mapa: true });
      resumo.abas.push(nome);
      resumo.formulas += resultado.formulas;
      for (const [id, n] of Object.entries(resultado.totais)) resumo.totais[id] += n;
    }
    cacheUnicas = null;
    return resumo;
  }

  // Legenda para o painel: categorias com nome, descrição, cor atual e se aparece com as opções atuais.
  function legenda() {
    const { analisarUnicas, cores } = opcoes();
    return Mapa.CATEGORIAS.map((cat) => ({ ...cat, cor: corDe(cat, cores), padrao: cat.cor, ativa: !cat.analise || analisarUnicas }));
  }

  // ---------- Leitura ----------

  async function abaAtiva() {
    return Excel.run(async (context) => {
      const aba = context.workbook.worksheets.getActiveWorksheet();
      aba.load("name");
      await context.sync();
      return aba.name;
    });
  }

  async function abasVisiveis() {
    return Excel.run(async (context) => {
      const abas = context.workbook.worksheets;
      abas.load("items/name,items/visibility");
      await context.sync();
      return abas.items.filter((a) => a.visibility === "Visible").map((a) => a.name);
    });
  }

  async function ler(nome) {
    return Excel.run(async (context) => {
      const aba = context.workbook.worksheets.getItem(nome);
      const usado = aba.getUsedRangeOrNullObject(true);
      usado.load("address,rowCount,columnCount");
      await context.sync();
      if (usado.isNullObject) return null;
      if (usado.rowCount * usado.columnCount > LIMITE_CELULAS) {
        throw new Error(`a aba ${nome} passa de ${LIMITE_CELULAS.toLocaleString("pt-BR")} células usadas`);
      }
      const ret = Enderecos.analisarRef(Enderecos.separar(usado.address).ref);
      const dados = {
        folha: nome, r0: ret.r1, c0: ret.c1, linhas: usado.rowCount, colunas: usado.columnCount,
        formulas: [], formulasR1C1: [], tipos: [],
      };
      const passo = Math.max(1, Math.floor(CELULAS_POR_LEITURA / dados.colunas));
      for (let i = 0; i < dados.linhas; i += passo) {
        const faixa = aba.getRangeByIndexes(dados.r0 - 1 + i, dados.c0 - 1, Math.min(passo, dados.linhas - i), dados.colunas);
        faixa.load("formulas,formulasR1C1,valueTypes");
        await context.sync();
        dados.formulas.push(...faixa.formulas);
        dados.formulasR1C1.push(...faixa.formulasR1C1);
        dados.tipos.push(...faixa.valueTypes);
      }
      dados.derramadas = await lerDerramadas(context, aba, usado, dados);
      return dados;
    });
  }

  // Células filhas de matrizes dinâmicas, para não aparecerem como números digitados.
  // Só procura se a aba tiver alguma; qualquer falha deixa o mapa sem essa distinção.
  async function lerDerramadas(context, aba, usado, dados) {
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.12")) return null;
    try {
      usado.load("hasSpill");
      await context.sync();
      if (usado.hasSpill === false) return null;
      const formulas = [];
      for (let i = 0; i < dados.linhas && formulas.length < MAX_DERRAMAMENTOS; i++) {
        for (let j = 0; j < dados.colunas; j++) {
          const v = dados.formulasR1C1[i][j];
          if (typeof v === "string" && v.startsWith("=")) formulas.push([i, j]);
        }
      }
      const derramadas = new Set();
      for (let k = 0; k < formulas.length; k += 2000) {
        const lote = formulas.slice(k, k + 2000).map(([i, j]) => {
          const d = aba.getRangeByIndexes(dados.r0 - 1 + i, dados.c0 - 1 + j, 1, 1).getSpillingToRangeOrNullObject();
          d.load("address");
          return { d, r: dados.r0 + i, c: dados.c0 + j };
        });
        await context.sync();
        for (const { d, r, c } of lote) {
          if (d.isNullObject) continue;
          const ret = Enderecos.analisarRef(Enderecos.separar(d.address).ref);
          for (let rr = ret.r1; rr <= ret.r2; rr++) {
            for (let cc = ret.c1; cc <= ret.c2; cc++) if (rr !== r || cc !== c) derramadas.add(`${rr},${cc}`);
          }
        }
      }
      return derramadas;
    } catch (e) {
      return null;
    }
  }

  // ---------- Pular de uma fórmula única para outra ----------

  // direcao: 1 próxima, -1 anterior. Devolve o endereço escolhido ou null se a aba não tiver nenhuma.
  async function irParaUnica(direcao) {
    const { folha, ativa } = await LupaExcel.lerSelecao().then((sel) => ({
      folha: sel.folha || Enderecos.separar(sel.ativa).folha,
      ativa: Enderecos.analisarRef(Enderecos.separar(sel.ativa).ref),
    }));
    const unicas = await unicasDa(folha);
    const alvo = Mapa.proximaUnica(unicas, { r: ativa.r1, c: ativa.c1 }, direcao);
    if (!alvo) return null;
    const endereco = `${Enderecos.prefixoFolha(folha)}!${Enderecos.formatarRef({ r1: alvo.r, c1: alvo.c, r2: alvo.r, c2: alvo.c })}`;
    await LupaExcel.selecionar(endereco);
    return endereco;
  }

  async function unicasDa(folha) {
    if (cacheUnicas && cacheUnicas.folha === folha && Date.now() - cacheUnicas.quando < VALIDADE_CACHE) {
      cacheUnicas.quando = Date.now();
      return cacheUnicas.unicas;
    }
    const dados = await ler(folha);
    const unicas = [];
    if (dados) {
      const { porCategoria } = Mapa.classificar(dados, { analisarUnicas: false });
      for (const id of CATEGORIAS_UNICAS) if (porCategoria[id]) unicas.push(...porCategoria[id]);
    }
    cacheUnicas = { folha, unicas, quando: Date.now() };
    return unicas;
  }

  return { opcoes, salvarOpcoes, legenda, abaAtiva, alternar, aplicar, aplicarEmTodas, remover, irParaUnica };
})();
