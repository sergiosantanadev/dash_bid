import test from "node:test";
import assert from "node:assert/strict";
import { buildGoalsIndex, matchGoalsToProduction, normalizeBidKey, normalizeKey } from "../src/data.js";

test("normaliza variações de texto usadas nas chaves CNV/BID", () => {
  assert.equal(normalizeKey("\uFEFF Centro  Médico "), "centro medico");
  assert.equal(normalizeKey("BID–20"), "bid-20");
  assert.equal(normalizeBidKey("9.1 - PARTOS"), normalizeBidKey("9.1 PARTOS"));
});

test("usa UNIDADE quando o CNV da produção não existe no arquivo de metas", () => {
  const result = matchGoalsToProduction([
    { cnv: "12345", unidade: "HMR", bid: "9.1 PARTOS" },
  ], [
    { cnv: "HMR", bid: "9.1 - Partos", meta: 436 },
  ]);

  assert.equal(result.matched.length, 1);
  assert.equal(result.matched[0].meta, 436);
});

test("informa combinações de produção que ainda não possuem meta", () => {
  const result = matchGoalsToProduction([
    { cnv: "HMR", bid: "9.1 PARTOS" },
    { cnv: "HMR", bid: "9.2 CIRURGIAS" },
  ], [
    { cnv: "HMR", bid: "9.1 - PARTOS", meta: 100 },
  ]);

  assert.equal(result.matched.length, 1);
  assert.equal(result.unmatchedProductionKeyCount, 1);
});

test("cruza uma meta uma vez para várias linhas da mesma produção", () => {
  const result = matchGoalsToProduction([
    { cnv: "Unidade A", bid: "BID 1" },
    { cnv: " unidade a ", bid: "bid 1" },
    { cnv: "Unidade B", bid: "BID 2" },
  ], [
    { cnv: "UNIDADE A", bid: "BID 1", meta: 100 },
    { cnv: "Unidade B", bid: "BID 2", meta: 200 },
  ]);

  assert.equal(result.matched.length, 2);
  assert.equal(result.matched.reduce((sum, goal) => sum + goal.meta, 0), 300);
  assert.equal(result.unmatchedProductionKeyCount, 0);
});

test("aceita repetição idêntica e rejeita metas conflitantes", () => {
  assert.equal(buildGoalsIndex([
    { cnv: "A", bid: "B", meta: 50 },
    { cnv: " a ", bid: "b", meta: 50 },
  ]).size, 1);

  assert.throws(() => buildGoalsIndex([
    { cnv: "A", bid: "B", meta: 50 },
    { cnv: "A", bid: "B", meta: 80 },
  ]), /metas diferentes/);
});
