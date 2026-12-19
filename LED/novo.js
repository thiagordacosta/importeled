(() => {
  function sheetQuery(query) {
    return new Promise((resolve, reject) => {
      const id = globalThis.ImporteLEDPublicSheetId;
      if (!/^[A-Za-z0-9_-]{20,}$/.test(id || '')) return reject(new Error('Planilha não configurada.'));
      const callback = `importeledExpert_${Date.now()}_${Math.random().toString(36).slice(2)}`;
      const url = new URL(`https://docs.google.com/spreadsheets/d/${id}/gviz/tq`);
      url.searchParams.set('gid','0'); url.searchParams.set('tq',query); url.searchParams.set('tqx',`responseHandler:${callback}`);
      const script=document.createElement('script');
      const cleanup=()=>{clearTimeout(timer);delete globalThis[callback];script.remove();};
      const timer=setTimeout(()=>{cleanup();reject(new Error('Planilha indisponível.'));},12000);
      globalThis[callback]=data=>{cleanup();const rows=data?.table?.rows;if(data?.status!=='ok'||!Array.isArray(rows))return reject(new Error('Planilha indisponível.'));resolve(rows);};
      script.onerror=()=>{cleanup();reject(new Error('Planilha indisponível.'));}; script.src=url.href;document.head.append(script);
    });
  }
  async function findLeadByEmail(email) {
    const normalized = email.trim().toLowerCase();
    if (!/^[^\s@'\\]+@[^\s@'\\]+\.[^\s@'\\]+$/.test(normalized)) return null;
    const rows=await sheetQuery(`select N, O, P, Q, R, S where lower(T) = '${normalized}'`);
    if (!rows.length) return null;
    const cells=rows[rows.length-1].c || [];
    const value=i=>String(cells[i]?.v ?? '');
    return {application:value(0),distanceIn:value(1),distanceOut:value(2),installation:value(3),purpose:value(4),area:value(5)};
  }
  const byId = id => document.getElementById(id);
  const strip = byId('pitches');
  async function loadPrices(environment) {
    const base = `data/prices_${environment}`;
    const unavailable = `Tabela ${environment} indisponível.`;
    if (location.protocol === 'file:') {
      await new Promise((resolve, reject) => {
        const script = document.createElement('script');
        script.src = base + '.local.js';
        script.onload = resolve;
        script.onerror = () => reject(new Error(unavailable));
        document.head.append(script);
      });
      return globalThis[environment + 'Preview'];
    }
    const response = await fetch(base + '.json', {cache: 'no-cache'});
    if (!response.ok) throw new Error(unavailable);
    return response.json();
  }
  const pricing = globalThis.ImporteLEDExpertPricing;
  const currency = new Intl.NumberFormat('pt-BR', {
    style: 'currency', currency: 'BRL', minimumFractionDigits: 0
  });
  const modelName = pitch => 'P' + pitch.toLocaleString('pt-BR');
  let index, quotes;

  function parsePair(text) {
    const match = String(text || '').toLowerCase().match(/(\d+(?:[.,]\d+)?)\s*[x×*]\s*(\d+(?:[.,]\d+)?)/);
    if (!match) return null;
    const width = Number(match[1].replace(',', '.'));
    const height = Number(match[2].replace(',', '.'));
    return width > 0 && height > 0 ? {width, height} : null;
  }

  function requestedDimensions(value) {
    const text = String(value ?? '').trim().toLowerCase();
    const match = text.match(/^(\d+(?:[.,]\d+)?)\s*(?:m|metros?)?\s*(?:x|×|\*|por)\s*(\d+(?:[.,]\d+)?)\s*(?:m|metros?)?$/);
    if (!match) return null;
    const width = Number(match[1].replace(',', '.'));
    const height = Number(match[2].replace(',', '.'));
    return width > 0 && height > 0 ? {width, height} : null;
  }

  function cabinetSize(model, family) {
    // Estudos de indoor fixo usam gabinete 640 × 480 mm, inclusive quando a tabela traz outro.
    if (family === 'indoor_fixed_front') return {width: 0.64, height: 0.48};
    const listed = parsePair(model.cabinet_mm);
    if (listed) return {width: listed.width / 1000, height: listed.height / 1000};
    if (String(family).startsWith('rental_')) return {width: 0.5, height: 1};
    return {width: 1, height: 1};
  }

  function moduleSize(model, cabinet) {
    const listed = parsePair(model.module_mm);
    if (listed) return {width: listed.width / 1000, height: listed.height / 1000};
    if (Math.abs(cabinet.width - 0.64) < 1e-9 || Math.abs(cabinet.width - 0.96) < 1e-9) return {width: 0.32, height: 0.16};
    return {width: 0.25, height: 0.25};
  }

  // Tamanho real montado, como nos estudos:
  // sobe para o próximo gabinete, salvo quando o que falta até a medida pedida
  // cabe em meio módulo. Na altura, meio módulo ainda fica no gabinete de baixo
  // (Up Garage: 2,00 m → 1,92 m). Na largura, meio módulo sobe
  // (Lucas: 4,00 m → 4,48 m).
  // Taxa FOB Shenzhen por operação, somada ao FOB do painel como nos estudos.
  const FOB_FEE_USD = 225;

  function cabinetCount(lengthM, cabinetM, moduleM, axis) {
    const length = Math.round(lengthM * 1000);
    const cabinet = Math.round(cabinetM * 1000);
    const module = Math.round(moduleM * 1000);
    const floor = Math.floor(length / cabinet);
    const remainder = length - floor * cabinet;
    if (remainder === 0) return Math.max(1, floor);
    const half = module / 2;
    const keepLower = floor >= 1 && (axis === 'height' ? remainder <= half : remainder < half);
    return keepLower ? floor : floor + 1;
  }

  function realPanel(dimensions, model, family) {
    if (!dimensions) return null;
    const cabinet = cabinetSize(model, family);
    const module = moduleSize(model, cabinet);
    const columns = cabinetCount(dimensions.width, cabinet.width, module.width, 'width');
    const rows = cabinetCount(dimensions.height, cabinet.height, module.height, 'height');
    const width = Math.round(columns * cabinet.width * 1000) / 1000;
    const height = Math.round(rows * cabinet.height * 1000) / 1000;
    return {width, height, columns, rows, area: Math.round(width * height * 1e6) / 1e6, cabinet};
  }

  function meters(value) {
    return value.toLocaleString('pt-BR', {minimumFractionDigits: 2, maximumFractionDigits: 3});
  }

  function installationLabel(lead, quote, seriesName) {
    const details = [/^sim/i.test(lead.installation) ? 'Instalação fixa' : 'Instalação móvel',
      quote.application === 'indoor' ? 'Ambiente interno' : 'Ambiente externo'];
    const outsourced = [lead.installation, lead.purpose].some(value => {
      const answer = value.replace(/_/g, ' ');
      return /terceirizada|(?:montagem|instalação) por terceiros/i.test(answer)
        && !/(?:n[aã]o|sem)\s+(?:é\s+)?(?:montagem\s+|instalação\s+)?(?:terceirizada|por terceiros)/i.test(answer);
    });
    if (outsourced) details.push('Montagem terceirizada');
    if (quote.family.startsWith('rental_')) details.push('Painel Rental');
    details.push('Série ' + seriesName);
    return details.join(' · ');
  }

  function configure(lead, table, environment, area, dimensions) {
    if (!/^(sim|n[aã]o)/i.test(lead.installation) || !lead.purpose.trim()) {
      throw new Error('Faltam informações técnicas no formulário. Fale com nosso time para concluir a estimativa.');
    }
    const rental = /^n[aã]o/i.test(lead.installation) || /alugar|publicidade/i.test(lead.purpose);
    const family = rental ? 'rental_' + environment : environment + '_fixed_front';
    if (!table[family]) throw new Error('Ainda não há preços para painéis fixos de ambiente externo.');
    const rows = table[family].filter(row => row.usd_per_m2 > 0 && row.lamp?.toLowerCase() !== 'sinyopto');
    if (!rows.length) throw new Error('Sem preços para esta configuração.');
    panelPreview.reset();
    const requested = pricing.formPitch(environment === 'outdoor' ? lead.distanceOut : lead.distanceIn);
    const closest = (items, pitch) => items.reduce((best, row) =>
      Math.abs(row.pitch - pitch) < Math.abs(best.pitch - pitch) ? row : best);
    const series = byId('series');
    series.replaceChildren();
    for (const name of new Set(rows.map(row => row.series))) {
      const button = document.createElement('button');
      button.type = 'button';
      button.value = button.textContent = name;
      series.append(button);
    }
    function chooseSeries(name, pitch) {
      const models = rows.filter(row => row.series === name);
      const pitches = [...new Set(models.map(row => row.pitch))].sort((a, b) => a - b);
      quotes = pitches.map(pixelPitch => {
        const model = models.filter(row => row.pitch === pixelPitch)
          .sort((a,b) => a.usd_per_m2 - b.usd_per_m2)[0];
        const built = realPanel(dimensions, model, family);
        const usedArea = built ? built.area : area;
        const {total, perM2} = ImporteLEDImportCost.calculate(usedArea * model.usd_per_m2 + FOB_FEE_USD, usedArea);
        return {application: environment, family, pitch: pixelPitch, area: usedArea, width: built?.width, height: built?.height,
          columns: built?.columns, rows: built?.rows, model, total, perM2};
      });
      const chosen = pitch ? closest(quotes, pitch) : quotes[Math.floor(quotes.length / 2)];
      byId('pitch-note').textContent = !pitch ? 'Pitch não informado. Selecione uma opção acima.'
        : chosen.pitch !== pitch ? modelName(pitch) + ' indisponível nesta série. Opção mais próxima: ' + modelName(chosen.pitch) + '.' : '';
      byId('installation').textContent = installationLabel(lead, chosen, name);
      for (const button of series.children) {
        button.setAttribute('aria-pressed', String(button.value === name));
      }
      renderPitches(quotes.indexOf(chosen));
    }
    chooseSeries((requested ? closest(rows, requested) : rows[0]).series, requested);
    byId('series-picker').hidden = false;
    series.onclick = event => {
      if (event.target.tagName === 'BUTTON') chooseSeries(event.target.value, quotes[index].pitch);
    };
  }

  function renderPitches(initialIndex) {
    strip.replaceChildren();
    quotes.forEach(({pitch, perM2}, i) => {
      const button = document.createElement('button');
      const price = document.createElement('small');
      const prefix = document.createElement('span');
      prefix.className = 'prefix';
      prefix.textContent = 'A partir de ';
      price.append(prefix, currency.format(perM2) + '/m²');
      button.append(modelName(pitch), price);
      button.onclick = () => selectPitch(i);
      strip.append(button);
    });
    selectPitch(initialIndex);
  }

  function selectPitch(i) {
    if (!quotes?.[i]) return;
    index = i;
    Array.from(strip.children).forEach((button, n) => {
      const offset = n - index;
      button.hidden = Math.abs(offset) > 3;
      button.className = Math.abs(offset) === 3 ? 'far' : Math.abs(offset) === 2 ? 'outer' : '';
      button.style.setProperty('--offset', offset);
      button.setAttribute('aria-pressed', String(offset === 0));
    });
    byId('prev').disabled = index === 0;
    byId('next').disabled = index === quotes.length - 1;
    const {area, total, perM2, model, width, height} = quotes[index];
    panelPreview.setModel(model, quotes[index].family);
    byId('series-note').textContent = [model.lamp, model.technology,
      model.refresh_hz && model.refresh_hz.toLocaleString('pt-BR') + ' Hz',
      model.cabinet_mm && 'Gabinete ' + model.cabinet_mm.replace('x', ' × ') + ' mm'
    ].filter(Boolean).join(' · ');
    byId('price').textContent = currency.format(perM2);
    const amount = document.createElement('strong');
    amount.textContent = currency.format(total);
    const size = width && height
      ? meters(width) + ' × ' + meters(height) + ' m (' + area.toLocaleString('pt-BR', {maximumFractionDigits: 6}) + ' m²)'
      : area.toLocaleString('pt-BR', {maximumFractionDigits: 6}) + ' m²';
    byId('total').replaceChildren('Total estimado para ' + size + ' · ', amount);
    const message = [
      'Olá, ImporteLED! Gostaria de confirmar esta cotação atualizada.',
      byId('installation').textContent,
      modelName(model.pitch) + ' · ' + byId('series-note').textContent,
      currency.format(perM2) + '/m²',
      byId('total').textContent
    ].join('\n');
    byId('whatsapp').href = 'https://wa.me/5551980295513?text=' + encodeURIComponent(message);
  }

  byId('prev').onclick = () => selectPitch(index - 1);
  byId('next').onclick = () => selectPitch(index + 1);
  strip.onkeydown = event => {
    if (!['ArrowLeft', 'ArrowRight'].includes(event.key)) return;
    event.preventDefault();
    selectPitch(index + (event.key === 'ArrowRight' ? 1 : -1));
    strip.children[index].focus();
  };

  byId('email').addEventListener('input', () => {
    byId('status').textContent = '';
    byId('area-help').hidden = true;
  });

  byId('lookup').addEventListener('submit', async event => {
    event.preventDefault();
    byId('submit').disabled = true;
    byId('email').readOnly = true;
    const status = byId('status');
    byId('area-help').hidden = true;
    status.textContent = 'Consultando o formulário…';
    try {
      const lead = await findLeadByEmail(byId('email').value);
      if (!lead) {
        status.textContent = 'E-mail não encontrado. Confira o endereço informado.';
        return;
      }
      const area = pricing.area(lead.area);
      if (!area || area < 6) {
        byId('area-help').hidden = Boolean(area);
        status.textContent = area ? 'A área mínima do painel é de 6 m².' : 'Não foi possível identificar a área no formulário.';
        return;
      }
      const environment = /outdoor|extern/i.test(lead.application) ? 'outdoor'
        : /indoor|intern/i.test(lead.application) ? 'indoor' : null;
      if (!environment) {
        status.textContent = 'Não foi possível identificar o ambiente no formulário.';
        return;
      }
      configure(lead, await loadPrices(environment), environment, area, requestedDimensions(lead.area));
      byId('lookup').hidden = true;
      byId('estimate').hidden = false;
      byId('price').parentElement.focus();
    } catch (error) {
      status.textContent = error.message;
    } finally {
      byId('submit').disabled = false;
      byId('email').readOnly = false;
    }
  });
  byId('change').addEventListener('click', () => {
    byId('lookup').hidden = false;
    byId('estimate').hidden = true;
    byId('status').textContent = '';
    byId('price').textContent = '';
    byId('installation').textContent = '';
    byId('whatsapp').removeAttribute('href');
    byId('series').onclick = null;
    quotes = index = undefined;
    strip.replaceChildren();
    byId('pitch-note').textContent = '';
    byId('total').textContent = '';
    byId('email').select();
  });
})();
