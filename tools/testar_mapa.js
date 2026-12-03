// Testes do mapa de fórmulas. Uso: node tools/testar_mapa.js
const assert = require("node:assert/strict");
const E = require("../docs/enderecos.js");
const Mapa = require("../docs/mapa.js");

// Aba "Modelo", a partir de B2 (r0 = 2, c0 = 2):
//      B          C            D            E
// 2  "Ano"       2025         2026         2027
// 3  "Receita"   100          =C3*1,1      =D3*1,1
// 4  "Custo"     =C3*0,6      =D3*0,6      =E3*0,5      <- E4 fora do padrão
// 5  "Lucro"     =C3-C4       =D3-D4       =E3-E4
// 6  "Câmbio"    =Premissas!B1  =[1]Ext!A1  =5*2
const A1 = [
  ["Ano", 2025, 2026, 2027],
  ["Receita", 100, "=C3*1.1", "=D3*1.1"],
  ["Custo", "=C3*0.6", "=D3*0.6", "=E3*0.5"],
  ["Lucro", "=C3-C4", "=D3-D4", "=E3-E4"],
  ["Câmbio", "=Premissas!B1", "=[1]Ext!A1", "=5*2"],
];
const R1C1 = [
  ["Ano", 2025, 2026, 2027],
  ["Receita", 100, "=RC[-1]*1.1", "=RC[-1]*1.1"],
  ["Custo", "=R[-1]C*0.6", "=R[-1]C*0.6", "=R[-1]C*0.5"],
  ["Lucro", "=R[-2]C-R[-1]C", "=R[-2]C-R[-1]C", "=R[-2]C-R[-1]C"],
  ["Câmbio", "=Premissas!R1C2", "=[1]Ext!R1C1", "=5*2"],
];
const TIPOS = [
  ["String", "Double", "Double", "Double"],
  ["String", "Double", "Double", "Double"],
  ["String", "Double", "Double", "Double"],
  ["String", "Double", "Double", "Double"],
  ["String", "Double", "Double", "Double"],
];
const dados = { folha: "Modelo", r0: 2, c0: 2, linhas: 5, colunas: 4, formulas: A1, formulasR1C1: R1C1, tipos: TIPOS };

const nomes = (lista) => lista.map(({ r, c }) => E.formatarRef({ r1: r, c1: c, r2: r, c2: c }));
const porNome = (resultado) => Object.fromEntries(
  Object.entries(resultado.porCategoria).filter(([, l]) => l.length).map(([id, l]) => [id, nomes(l)]));

// Sem análise das únicas: o padrão de cópia aparece e E4 se destaca como única.
assert.deepEqual(porNome(Mapa.classificar(dados)), {
  entrada: ["C2", "D2", "E2", "C3"],
  unica: ["D3", "C4", "E4", "C5", "C6", "D6", "E6"],
  direita: ["E3", "D4", "D5", "E5"],
});

// Com análise: as únicas com outra aba, outro arquivo e sem referência ganham categoria própria.
const analisado = Mapa.classificar(dados, { analisarUnicas: true });
assert.deepEqual(porNome(analisado), {
  entrada: ["C2", "D2", "E2", "C3"],
  unica: ["D3", "C4", "E4", "C5"],
  direita: ["E3", "D4", "D5", "E5"],
  externa: ["D6"],
  outraAba: ["C6"],
  semRef: ["E6"],
});
assert.equal(analisado.formulas, 11);
assert.equal(analisado.totais.entrada, 4);

// Copiadas para baixo e nas duas direções.
const bloco = Mapa.classificar({
  folha: "P", r0: 1, c0: 1, linhas: 3, colunas: 2,
  formulas: [["=1", "=1"], ["=1", "=1"], ["=1", "=1"]],
  formulasR1C1: [["=1", "=1"], ["=1", "=1"], ["=1", "=1"]],
});
assert.deepEqual(porNome(bloco), { unica: ["A1"], direita: ["B1"], baixo: ["A2", "A3"], ambas: ["B2", "B3"] });

// Sem valueTypes: número é o que vier como number. Texto, vazio e lógico não entram.
const semTipos = Mapa.classificar({
  folha: "P", r0: 1, c0: 1, linhas: 1, colunas: 4,
  formulas: [[5, "a", "", true]], formulasR1C1: [[5, "a", "", true]],
});
assert.deepEqual(porNome(semTipos), { entrada: ["A1"] });

// Células derramadas de matriz dinâmica não contam como número digitado.
const comMatriz = Mapa.classificar({
  folha: "P", r0: 1, c0: 1, linhas: 3, colunas: 1,
  formulas: [["=SEQUENCE(3)"], [2], [3]], formulasR1C1: [["=SEQUENCE(3)"], [2], [3]],
  tipos: [["Double"], ["Double"], ["Double"]], derramadas: new Set(["2,1", "3,1"]),
});
assert.deepEqual(porNome(comMatriz), { unica: ["A1"], derramada: ["A2", "A3"] });

// Análise de uma fórmula única.
assert.equal(Mapa.analisarUnica("='C:\\Pasta\\[Base.xlsx]Plan1'!A1*2", "Modelo"), "externa");
assert.equal(Mapa.analisarUnica("='Outra aba'!A1+A2", "Modelo"), "outraAba");
assert.equal(Mapa.analisarUnica("=modelo!A1+A2", "Modelo"), "unica");
assert.equal(Mapa.analisarUnica("=SUM(Vendas)", "Modelo"), "unica");
assert.equal(Mapa.analisarUnica("=TODAY()+30", "Modelo"), "semRef");
assert.equal(Mapa.analisarUnica('=IF(TRUE,"x",1)', "Modelo"), "semRef");
assert.equal(Mapa.analisarUnica("=SUM(Tabela1[Valor])", "Modelo"), "unica");

// Grupos para colorir: retângulos, cores trocadas e categorias desligadas.
const g = Mapa.grupos("Modelo", analisado, { unica: "#FF0000", direita: "" });
assert.deepEqual(g.map((x) => [x.categoria, x.cor, x.rets.map(E.formatarRef)]), [
  ["entrada", "#FFF2CC", ["C2:C3", "D2:E2"]],
  ["unica", "#FF0000", ["D3", "C4:C5", "E4"]],
  ["externa", "#FF7C80", ["D6"]],
  ["outraAba", "#CDB4E6", ["C6"]],
  ["semRef", "#BFBFBF", ["E6"]],
]);

// Próxima e anterior fórmula única, dando a volta.
const unicas = [{ r: 3, c: 4 }, { r: 4, c: 3 }, { r: 4, c: 5 }];
assert.deepEqual(Mapa.proximaUnica(unicas, { r: 3, c: 4 }), { r: 4, c: 3 });
assert.deepEqual(Mapa.proximaUnica(unicas, { r: 4, c: 5 }), { r: 3, c: 4 });
assert.deepEqual(Mapa.proximaUnica(unicas, { r: 4, c: 4 }, -1), { r: 4, c: 3 });
assert.deepEqual(Mapa.proximaUnica(unicas, { r: 1, c: 1 }, -1), { r: 4, c: 5 });
assert.equal(Mapa.proximaUnica([], { r: 1, c: 1 }), null);

console.log("mapa.js: todos os testes passaram");
