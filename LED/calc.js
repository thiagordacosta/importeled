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
    const pitch = Math.max(...options.map(x => Number(x.pitch)));
    const models = options.filter(x => Number(x.pitch) === pitch).sort((a,b) => Number(a.usd_per_m2) - Number(b.usd_per_m2));
    const lamps = [...new Set(models.map(x => String(x.lamp || "Não informado")))];
    const lamp = selectedLamp === undefined ? lamps[0] : selectedLamp;
    const selected = models.find(x => String(x.lamp || "Não informado") === lamp);
    if (!selected) throw new Error("Não há preço para a lâmpada selecionada.");
    return { area: size, application, family, pitch, lamp, lamps, total: size * Number(selected.usd_per_m2) * NATIONALIZATION_FACTOR };
  }
  function surnameChoices(fullName) {
    const words = String(fullName || "").trim().split(/\s+/).filter(Boolean);
    if (words.length < 2) throw new Error("Não foi possível confirmar o sobrenome informado no formulário. Entre em contato com nosso time.");
    const surname = words.at(-1);
    const normalize = value => value.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
    const distractors = ["Silva", "Santos", "Oliveira", "Souza", "Costa", "Almeida", "Lima"]
      .filter(name => normalize(name) !== normalize(surname));
    const shuffle = items => {
      for (let i = items.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [items[i], items[j]] = [items[j], items[i]];
      }
      return items;
    };
    return { correct: surname, choices: shuffle([surname, ...shuffle(distractors).slice(0, 3)]) };
  }
  if (typeof module !== "undefined" && module.exports) module.exports = { area, estimate, surnameChoices };
  if (typeof document === "undefined") return;
  const status = document.querySelector("#status"), result = document.querySelector("#result");
  function sheetQuery(spreadsheetId, query) {
    return new Promise((resolve, reject) => {
      if (!/^[a-zA-Z0-9_-]{20,}$/.test(spreadsheetId)) return reject(new Error("A planilha de consulta ainda não está configurada."));
      const callback = `importeledLookup_${Date.now()}_${Math.random().toString(36).slice(2)}`;
      const script = document.createElement("script");
      const url = new URL(`https://docs.google.com/spreadsheets/d/${spreadsheetId}/gviz/tq`);
      url.searchParams.set("gid", "0"); url.searchParams.set("tq", query);
      url.searchParams.set("tqx", `responseHandler:${callback}`);
      const cleanup = () => { clearTimeout(timeout); delete globalThis[callback]; script.remove(); };
      const timeout = setTimeout(() => { cleanup(); reject(new Error("Não foi possível acessar a planilha. Tente novamente mais tarde.")); }, 12000);
      globalThis[callback] = data => {
        cleanup();
        if (data.status !== "ok" || !data.table?.rows?.length) return reject(new Error("Não encontramos uma resposta na planilha."));
        resolve(data.table.rows);
      };
      script.onerror = () => { cleanup(); reject(new Error("Não foi possível acessar a planilha. Tente novamente mais tarde.")); };
      script.src = url.href; document.head.appendChild(script);
    });
  }
  async function lookup(spreadsheetId) {
    const rows = await sheetQuery(spreadsheetId, "select N, Q, R, S");
    const cells = rows.at(-1).c || [];
    const value = index => String(cells[index]?.v ?? "");
    const names = await sheetQuery(spreadsheetId, `select U limit 1 offset ${rows.length - 1}`);
    return { lead: {application: value(0), installation: value(1), purpose: value(2), area: value(3)}, fullName: String(names[0].c?.[0]?.v ?? "") };
  }
  async function showLatest() {
    status.textContent = "Consultando a resposta mais recente…";
    try {
      if (!globalThis.ImporteLEDPublicSheetId) throw new Error("A planilha de consulta ainda não está configurada.");
      const response = await lookup(globalThis.ImporteLEDPublicSheetId);
      if (!response || !response.lead) throw new Error("Ainda não encontramos uma resposta para calcular.");
      const challenge = surnameChoices(response.fullName);
      const verification = document.querySelector("#verification");
      const choices = document.querySelector("#surname-choices");
      const quote = estimate(response.lead, globalThis.ImporteLEDPriceTable);
      const updateConsultant = current => {
        const brl = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL" });
        const usd = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "USD" });
        const family = `${current.family.startsWith("rental") ? "Rental" : "Fixo"} ${current.application}`;
        const area = current.area.toLocaleString("pt-BR");
        const pitch = current.pitch.toLocaleString("pt-BR", { maximumFractionDigits: 3 });
        const purpose = String(response.lead.purpose).replaceAll("_", " ");
        const wall = /^sim/i.test(response.lead.installation) ? "sim" : "não";
        const message = `Olá, autorizo a ImporteLED a me atender sobre esta estimativa de painel de LED: ${family}, ${area} m², P${pitch}, lâmpada ${current.lamp}, finalidade: ${purpose}, fixação na parede: ${wall}. Origem por m²: ${usd.format(current.total / NATIONALIZATION_FACTOR / current.area)}. Origem total: ${usd.format(current.total / NATIONALIZATION_FACTOR)}. Nacionalizado por m²: ${brl.format(current.total / current.area)}. Nacionalizado total estimado: ${brl.format(current.total)} (origem × 2 × cotação fixa de R$ 6,00). Se eu pedir PARAR, não quero receber novos contatos.`;
        const url = `https://wa.me/5551980295513?text=${encodeURIComponent(message)}`;
        document.querySelectorAll('#consultant, .business-content a.btn, .business-content a[href*="wa.me/"], .business-content a[href*="whatsapp.com/"]').forEach(link => {
          link.href = url;
          link.textContent = "Validar com um consultor";
          link.target = "_blank";
          link.rel = "noopener noreferrer";
        });
      };
      updateConsultant(quote);
      const lampSelect = document.querySelector("#lamp-select");
      lampSelect.replaceChildren(...quote.lamps.map(lamp => new Option(lamp, lamp)));
      lampSelect.value = quote.lamp;
      lampSelect.disabled = quote.lamps.length < 2;
      document.querySelector("#lamp-help").textContent = quote.lamps.length < 2 ? "Há uma lâmpada disponível para este modelo." : "Escolha outra lâmpada para atualizar a estimativa.";
      lampSelect.addEventListener("change", () => {
        try {
          const updated = estimate(response.lead, globalThis.ImporteLEDPriceTable, lampSelect.value);
          const currency = new Intl.NumberFormat("pt-BR", {style:"currency",currency:"BRL"});
          document.querySelector("#national-price").textContent = `${currency.format(updated.total / updated.area / 0.6242)} / m²`;
          document.querySelector("#savings-unit").textContent = `${currency.format(updated.total / updated.area / 0.6242 - updated.total / updated.area)} / m² (37,58%)`;
          document.querySelector("#total").textContent = currency.format(updated.total);
          document.querySelector("#unit-total").textContent = `${currency.format(updated.total / updated.area)} / m²`;
          updateConsultant(updated);
          status.textContent = "";
        } catch (error) { status.textContent = error.message; }
      });
      const set = (id, value) => { document.getElementById(id).textContent = value; };
      const currency = new Intl.NumberFormat("pt-BR", {style:"currency",currency:"BRL"});
      set("national-price", `${currency.format(quote.total / quote.area / 0.6242)} / m²`);
      set("savings-unit", `${currency.format(quote.total / quote.area / 0.6242 - quote.total / quote.area)} / m² (37,58%)`);
      set("total", currency.format(quote.total));
      set("unit-total", `${currency.format(quote.total / quote.area)} / m²`);
      set("area", `${quote.area.toLocaleString("pt-BR")} m²`);
      document.querySelector("#area-notice").hidden = quote.area >= 6;
      const minimumMessage = `Olá, autorizo a ImporteLED a me atender sobre um painel de LED de ${quote.area.toLocaleString("pt-BR")} m². Gostaria de validar as opções, pois a área mínima informada é de 6 m². Se eu pedir PARAR, não quero receber novos contatos.`;
      document.querySelector("#minimum-consultant").href = `https://wa.me/5551980295513?text=${encodeURIComponent(minimumMessage)}`;
      document.querySelector("#quote-content").hidden = quote.area < 6;
      set("family", `${quote.application === "indoor" ? "Interno" : "Externo"} · ${quote.family.startsWith("rental") ? "móvel / locação" : "fixo"}`);
      set("pitch", `P${quote.pitch.toLocaleString("pt-BR", {maximumFractionDigits:3})}`);
      choices.replaceChildren(...challenge.choices.map(name => {
        const button = document.createElement("button");
        button.type = "button"; button.textContent = name;
        button.addEventListener("click", () => {
          choices.querySelectorAll("button").forEach(option => { option.disabled = true; });
          if (name !== challenge.correct) {
            status.textContent = "Não foi possível acessar o orçamento. O sobrenome selecionado está incorreto.";
            return;
          }
          verification.hidden = true; document.querySelector("#business-content").hidden = quote.area < 6; document.querySelector("#verification-intro").hidden = true; document.querySelector("#verification-gap").hidden = false; result.hidden = false; status.textContent = "";
        });
        return button;
      }));
      verification.hidden = false; status.textContent = "";
    } catch (error) { status.textContent = error.message || "Não foi possível consultar. Tente novamente."; }
  }
  showLatest();
})();
