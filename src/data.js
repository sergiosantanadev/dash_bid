export const normalizeKey = (value) =>
  String(value ?? "")
    .replace(/^\uFEFF/, "")
    .trim()
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[\u2010-\u2015]/g, "-")
    .replace(/\s+/g, " ");

export const makeGoalKey = (cnv, bid) =>
  `${normalizeKey(cnv)}::${normalizeBidKey(bid)}`;

// Arquivos diferentes frequentemente representam a mesma categoria como
// "9.1 PARTOS" ou "9.1 - PARTOS". Os separadores não mudam sua identidade.
export const normalizeBidKey = (value) =>
  normalizeKey(value).replace(/[.\-_\s/]+/g, "");

// Cada combinação CNV/BID possui uma única meta. Repetições idênticas são
// ignoradas; valores diferentes são inválidos para evitar totais silenciosamente incorretos.
export const buildGoalsIndex = (goals) => {
  const index = new Map();

  goals.forEach((goal) => {
    const key = makeGoalKey(goal.cnv, goal.bid);
    if (key === "::") return;

    const existing = index.get(key);
    if (existing && existing.meta !== goal.meta) {
      throw new Error(`Existem metas diferentes para CNV "${goal.cnv}" e BID "${goal.bid}". Corrija a duplicidade no arquivo de metas.`);
    }
    if (!existing) index.set(key, goal);
  });

  return index;
};

export const matchGoalsToProduction = (production, goals) => {
  const goalsIndex = buildGoalsIndex(goals);
  const productionKeys = new Set();
  const matchedKeys = new Set();

  production.forEach((row) => {
    if (!row.cnv || !row.bid) return;

    productionKeys.add(makeGoalKey(row.cnv, row.bid));
    // CNV é a fonte preferencial. UNIDADE é usada somente se não houver uma
    // meta para o CNV, pois alguns arquivos de produção usam códigos distintos.
    const candidateKeys = [
      makeGoalKey(row.cnv, row.bid),
      row.unidade ? makeGoalKey(row.unidade, row.bid) : null,
    ].filter(Boolean);
    const matchingKey = candidateKeys.find((key) => goalsIndex.has(key));
    if (matchingKey) matchedKeys.add(matchingKey);
  });

  const matched = [...matchedKeys].map((key) => goalsIndex.get(key));

  return {
    matched,
    productionKeyCount: productionKeys.size,
    unmatchedProductionKeyCount: productionKeys.size - matchedKeys.size,
  };
};
