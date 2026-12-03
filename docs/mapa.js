/* Mapa de fórmulas: classifica cada célula de uma aba pelo conteúdo, para revelar fórmulas
   inconsistentes, números digitados e referências a outras abas ou arquivos.
   Puro: recebe as fórmulas já lidas do Excel (Range.formulas, Range.formulasR1C1 e Range.valueTypes). */
(function (raiz) {
  "use strict";

  const carregar = (global, caminho) =>
    typeof module !== "undefined" && module.exports ? require(caminho) : raiz[global];
  const E = carregar("Enderecos", "./enderecos.js");
  const F = carregar("Formula", "./formula.js");
  const B = carregar("Blocos", "./blocos.js");

  // Ordem da legenda. As três "únicas com..." só aparecem com a análise das fórmulas únicas ligada.
  const CATEGORIAS = [
    { id: "entrada", nome: "Números digitados", descricao: "Números sem fórmula: dados fixos na planilha", cor: "#FFF2CC" },
    { id: "unica", nome: "Fórmulas únicas", descricao: "Diferentes da fórmula à esquerda e da de cima: início de uma cópia ou fórmula fora do padrão", cor: "#F8CBAD" },
    { id: "direita", nome: "Copiadas para a direita", descricao: "Iguais à fórmula da célula à esquerda", cor: "#E2EFDA" },
    { id: "baixo", nome: "Copiadas para baixo", descricao: "Iguais à fórmula da célula de cima", cor: "#DDEBF7" },
    { id: "ambas", nome: "Copiadas para a direita e para baixo", descricao: "Iguais à fórmula da esquerda e à de cima", cor: "#E4DFEC" },
    { id: "externa", nome: "Únicas com referência a outro arquivo", descricao: "Fórmulas únicas que usam células de outra pasta de trabalho", cor: "#FF7C80", analise: true },
    { id: "outraAba", nome: "Únicas com referência a outra aba", descricao: "Fórmulas únicas que usam células de outra aba", cor: "#CDB4E6", analise: true },
    { id: "semRef", nome: "Únicas sem referência", descricao: "Fórmulas únicas sem nenhuma célula ou nome: números fixos escritos como fórmula", cor: "#BFBFBF", analise: true },
    { id: "derramada", nome: "Resultado de matriz dinâmica", descricao: "Células preenchidas pelo derramamento de uma fórmula", cor: "#EDEDED" },
  ];

  const ehFormula = (v) => typeof v === "string" && v.startsWith("=");

  // dados: { folha, r0, c0, linhas, colunas, formulas, formulasR1C1, tipos?, derramadas? }
  //   tipos: Range.valueTypes ("Double", "String"...); sem ele, número é o que vier como number.
  //   derramadas: Set de "linha,coluna" das células filhas de uma matriz dinâmica (sem a âncora).
  // opcoes: { analisarUnicas }
  // Devolve { porCategoria: { id: [{ r, c }] }, totais: { id: n }, formulas: n }
  function classificar(dados, { analisarUnicas = false } = {}) {
    const { folha, r0, c0, linhas, colunas, formulas, formulasR1C1, tipos, derramadas } = dados;
    const porCategoria = Object.fromEntries(CATEGORIAS.map((c) => [c.id, []]));
    let totalFormulas = 0;
    const r1c1 = (i, j) => (i >= 0 && j >= 0 ? formulasR1C1[i][j] : null);
    for (let i = 0; i < linhas; i++) {
      for (let j = 0; j < colunas; j++) {
        const r = r0 + i;
        const c = c0 + j;
        if (derramadas && derramadas.has(`${r},${c}`)) {
          porCategoria.derramada.push({ r, c });
          continue;
        }
        const chave = formulasR1C1[i][j];
        if (!ehFormula(chave)) {
          const numero = tipos ? tipos[i][j] === "Double" : typeof chave === "number";
          if (numero && chave !== "" && chave !== null) porCategoria.entrada.push({ r, c });
          continue;
        }
        totalFormulas++;
        const igualEsquerda = r1c1(i, j - 1) === chave;
        const igualCima = r1c1(i - 1, j) === chave;
        let categoria = igualEsquerda && igualCima ? "ambas" : igualEsquerda ? "direita" : igualCima ? "baixo" : "unica";
        if (categoria === "unica" && analisarUnicas) categoria = analisarUnica(formulas[i][j], folha);
        porCategoria[categoria].push({ r, c });
      }
    }
    const totais = Object.fromEntries(Object.entries(porCategoria).map(([id, lista]) => [id, lista.length]));
    return { porCategoria, totais, formulas: totalFormulas };
  }

  // Fórmula única (em inglês, estilo A1): outro arquivo, outra aba, sem referência ou "unica".
  function analisarUnica(formula, folha) {
    let tokens;
    try {
      tokens = F.tokenizar(formula);
    } catch (e) {
      return "unica";
    }
    let temReferencia = false;
    let outraAba = false;
    for (const t of tokens) {
      if (t.tipo !== "ref" && t.tipo !== "nome" && t.tipo !== "estruturada") continue;
      temReferencia = true;
      const { folha: alvo } = t.tipo === "estruturada" ? { folha: null } : E.separar(t.texto);
      if (!alvo) continue;
      if (alvo.includes("[")) return "externa";
      if (!folha || alvo.toUpperCase() !== folha.toUpperCase()) outraAba = true;
    }
    if (outraAba) return "outraAba";
    return temReferencia ? "unica" : "semRef";
  }

  // Grupos prontos para colorir: [{ categoria, folha, rets, cor }], sem as categorias desligadas
  // (cor vazia ou ausente em "cores") e sem as "únicas com..." quando a análise está desligada.
  function grupos(folha, resultado, cores = {}) {
    const saida = [];
    for (const cat of CATEGORIAS) {
      const celulas = resultado.porCategoria[cat.id];
      const cor = cat.id in cores ? cores[cat.id] : cat.cor;
      if (!celulas.length || !cor) continue;
      saida.push({ categoria: cat.id, folha, rets: B.retangulos(celulas), cor });
    }
    return saida;
  }

  // Próxima (ou anterior) fórmula única na ordem de leitura, a partir da célula { r, c }.
  // unicas: [{ r, c }] de uma aba. Dá a volta no fim da aba. null se não houver nenhuma.
  function proximaUnica(unicas, { r, c }, direcao = 1) {
    if (!unicas.length) return null;
    const ordem = [...unicas].sort((a, b) => a.r - b.r || a.c - b.c);
    const depois = (u) => u.r > r || (u.r === r && u.c > c);
    const antes = (u) => u.r < r || (u.r === r && u.c < c);
    if (direcao > 0) return ordem.find(depois) || ordem[0];
    return [...ordem].reverse().find(antes) || ordem[ordem.length - 1];
  }

  const api = { CATEGORIAS, classificar, analisarUnica, grupos, proximaUnica };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else raiz.Mapa = api;
})(this);
