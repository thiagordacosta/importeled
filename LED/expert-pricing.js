(() => {
  const EXCHANGE_RATE = 6;
  const NATIONALIZATION_FACTOR = 2 * EXCHANGE_RATE;
  function area(value) {
    const text = String(value ?? "").trim().toLowerCase();
    const number = s => Number(s.replace(",", "."));
    const dimensions = text.match(/^(\d+(?:[.,]\d+)?)\s*(?:m|metros?)?\s*(?:x|×|\*|por)\s*(\d+(?:[.,]\d+)?)\s*(?:m|metros?)?$/);
    const single = text.match(/^(\d+(?:[.,]\d+)?)\s*(?:m²|m2|metros?\s+quadrados?)?$/);
    const result = dimensions ? number(dimensions[1]) * number(dimensions[2]) : single ? number(single[1]) : 0;
    return result > 0 && result <= 10000 ? result : null;
  }
  function formPitch(value) {
    const matches = [...String(value || '').matchAll(/(?:^|[^a-z0-9])p\s*(\d+(?:[.,]\d+)?)/gi)];
    const pitches = matches.map(match => Number(match[1].replace(',', '.'))).filter(value => Number.isFinite(value) && value > 0);
    return pitches.length ? Math.max(...pitches) : null;
  }
  function estimate(lead, table, selectedLamp) {
    const application = /outdoor|extern/i.test(lead.application) ? "outdoor" : /indoor|intern/i.test(lead.application) ? "indoor" : null;
    const installation = /^sim/i.test(lead.installation) ? "fixed" : /^n[aã]o/i.test(lead.installation) ? "mobile" : null;
    if (!application || !installation || !String(lead.purpose || "").trim()) throw new Error("Faltam informações técnicas no formulário. Fale com nosso time para concluir a estimativa.");
    const rental = installation === "mobile" || /alugar|publicidade/i.test(lead.purpose);
    const family = rental ? `rental_${application}` : `${application}_fixed_front`;
    const size = area(lead.area);
    if (!size) throw new Error("Não foi possível identificar uma área exata no formulário. Fale com nosso time para confirmar as medidas.");
    const options = (table?.[family] || []).filter(x => String(x.lamp || "").trim().toLowerCase() !== "sinyopto" && Number.isFinite(Number(x.pitch)) && Number(x.pitch) > 0 && Number.isFinite(Number(x.usd_per_m2)) && Number(x.usd_per_m2) > 0);
    if (!options.length) throw new Error("Não há preço disponível para esta configuração.");
    const distance = application === 'indoor' ? lead.distanceIn : lead.distanceOut;
    const requestedPitch = lead.pixelPitch != null ? Number(lead.pixelPitch) : formPitch(distance);
    if (!Number.isFinite(requestedPitch) || requestedPitch <= 0) throw new Error("Não foi possível identificar o pixel pitch na resposta do formulário.");
    const pitches = [...new Set(options.map(item => Number(item.pitch)))];
    const pitch = pitches.sort((a,b) => Math.abs(a-requestedPitch)-Math.abs(b-requestedPitch) || a-b)[0];
    if (Math.abs(pitch-requestedPitch) / requestedPitch > 0.1) throw new Error("Não há modelo com pitch próximo ao informado nesta configuração.");
    const models = options.filter(x => Number(x.pitch) === pitch).sort((a,b) => Number(a.usd_per_m2) - Number(b.usd_per_m2));
    if (!models.length) throw new Error("Não há preço disponível para o pixel pitch informado nesta configuração.");
    const lamps = [...new Set(models.map(x => String(x.lamp || "Não informado")))];
    const lamp = selectedLamp === undefined ? lamps[0] : selectedLamp;
    const selected = models.find(x => String(x.lamp || "Não informado") === lamp);
    if (!selected) throw new Error("Não há preço para a lâmpada selecionada.");
    return { area: size, application, family, pitch, requestedPitch, lamp, lamps, total: size * Number(selected.usd_per_m2) * NATIONALIZATION_FACTOR };
  }
  if (typeof module !== "undefined" && module.exports) module.exports = { area, estimate, formPitch };
  else globalThis.ImporteLEDExpertPricing = { area, estimate, formPitch };
})();
