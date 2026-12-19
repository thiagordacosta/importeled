// Premissas do estudo v3: um painel (uma adição), FOB marítimo, sem créditos.
// Valores por operação. Alterações de área afetam o FOB e o rateio por m².
(() => {
  const defaults = Object.freeze({
    exchangeRate: 5.7691, exchangeMarkup: 0.03, expenseMarkup: 0.04,
    freightUsd: 50, insuranceUsd: 50, localFeesUsd: 80, documentsUsd: 95,
    handlingBrl: 24.50, storageBrl: 1737, deliveryBrl: 2000,
    brokerBrl: 1621, otherBrl: 450, siscomexBrl: 154.23,
    afrmmRate: 0.10, afrmmFixedBrl: 21.20,
    iiRate: 0.108, ipiRate: 0.15, pisRate: 0.021, cofinsRate: 0.0965, icmsRate: 0.17
  });

  function calculate(fobUsd, area, overrides = {}) {
    if (![area, fobUsd].every(n => Number.isFinite(n) && n > 0)) {
      throw new RangeError('Área e valor FOB devem ser positivos.');
    }
    const p = {...defaults, ...overrides};
    if (Object.entries(p).some(([key, v]) => !Object.hasOwn(defaults, key) || !Number.isFinite(v) || v < 0)
        || !p.exchangeRate || p.icmsRate >= 1) {
      throw new RangeError('Parâmetros de importação inválidos.');
    }

    // Impostos!H7:H11. O acréscimo de despesas só entra no desembolso.
    const exchangeRate = p.exchangeRate * (1 + p.exchangeMarkup);
    const goods = fobUsd * exchangeRate;
    const freight = p.freightUsd * exchangeRate;
    const insurance = p.insuranceUsd * exchangeRate;
    const customsValue = goods + freight + insurance + p.handlingBrl;

    // Despesas de Importação!M6:M22
    const expenseRate = exchangeRate * (1 + p.expenseMarkup);
    const localFees = p.localFeesUsd * expenseRate;
    const expenses = (p.freightUsd + p.insuranceUsd + p.documentsUsd) * expenseRate
      + localFees + p.handlingBrl + p.storageBrl + p.deliveryBrl + p.brokerBrl + p.otherBrl;

    // Impostos!H16:S16 e Estudo!F35:F36. Só as despesas marcadas "Sim"
    // compõem a base do ICMS, além das taxas e dos demais tributos.
    const afrmm = (freight + p.handlingBrl) * p.afrmmRate + p.afrmmFixedBrl;
    const customsExpenses = localFees + p.storageBrl + p.brokerBrl + p.siscomexBrl + afrmm;
    const ii = customsValue * p.iiRate;
    const ipi = (customsValue + ii) * p.ipiRate;
    const pis = customsValue * p.pisRate;
    const cofins = customsValue * p.cofinsRate;
    const federal = ii + ipi + pis + cofins;
    const icms = (customsValue + federal + customsExpenses) / (1 - p.icmsRate) * p.icmsRate;
    const taxesAndFees = federal + icms + afrmm + p.siscomexBrl;

    // Estudo!F54:F56. Arredondamento apenas na apresentação.
    const total = goods + expenses + taxesAndFees;
    return {exchangeRate, goods, customsValue, expenses, customsExpenses, ii, ipi, pis,
      cofins, icms, afrmm, siscomex: p.siscomexBrl, taxesAndFees, total,
      perM2: total / area, nationalizationRate: (expenses + taxesAndFees) / goods};
  }

  const api = {calculate, defaults};
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else globalThis.ImporteLEDImportCost = api;
})();
