/* ============================================================
   DASHBOARD FINANCEIRO EXECUTIVO — VET CAMPO
   script.js — ES6 puro, sem frameworks adicionais
   ============================================================ */

'use strict';

/* ─── CONFIGURAÇÃO CENTRAL ─────────────────────────────── */
const CFG = {
  months: ['Jan','Fev','Mar','Abr','Mai','Jun','Jul','Ago','Set','Out','Nov','Dez'],
  colors: {
    blue:   '#2563EB', blueL: '#3B82F6', blueGlow: 'rgba(37,99,235,0.25)',
    green:  '#22C55E', red: '#EF4444', yellow: '#F59E0B',
    purple: '#8B5CF6', cyan: '#06B6D4', orange: '#F97316',
    greenA: 'rgba(34,197,94,0.18)', redA: 'rgba(239,68,68,0.18)',
    blueA:  'rgba(37,99,235,0.18)',
  },
  chartInstances: {},
  rawData: null,
  localData: null,
  activePage: 'dashboard',
  activeYear: 'Ano 1',
  sidebarCollapsed: false,
  theme: 'dark',
};

/* ─── FORMATADORES ──────────────────────────────────────── */
const fmtBRL = v =>
  new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 }).format(v || 0);
const fmtPct = v => (isNaN(v) || !isFinite(v) ? '—' : `${v >= 0 ? '+' : ''}${v.toFixed(1)}%`);
const num    = v => (typeof v === 'number' ? v : 0);

/* ─── LEITURA DA PLANILHA ───────────────────────────────── */
function parseWorkbook(arrayBuffer) {
  const wb   = XLSX.read(arrayBuffer, { type: 'array' });
  const ws   = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  // Encontrar linha de cabeçalho (contém "Mês 1")
  let headerRowIdx = -1;
  for (let i = 0; i < rows.length; i++) {
    if (rows[i] && rows[i].some(c => typeof c === 'string' && c.includes('Mês 1'))) {
      headerRowIdx = i;
      break;
    }
  }
  if (headerRowIdx === -1) throw new Error('Cabeçalho de meses não encontrado.');

  // Coluna de cada mês (Mês 1…Mês 12)
  const header   = rows[headerRowIdx];
  const colStart = header.findIndex(c => typeof c === 'string' && c.includes('Mês 1'));
  const MONTHS   = 12;

  // Helper: busca linha por texto parcial, retorna valores dos 12 meses
  function findRow(keyword) {
    for (let i = headerRowIdx + 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r) continue;
      const lbl = r.find(c => typeof c === 'string' && c.trim().toLowerCase().includes(keyword.toLowerCase()));
      if (lbl) {
        const vals = [];
        for (let m = 0; m < MONTHS; m++) vals.push(num(r[colStart + m]));
        return vals;
      }
    }
    return Array(MONTHS).fill(0);
  }

  // Saldo inicial (linha com "SALDO INICIAL")
  let saldoInicial = 0;
  for (let i = headerRowIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r) continue;
    if (r.some(c => typeof c === 'string' && c.includes('SALDO INICIAL'))) {
      const v = r.find(c => typeof c === 'number');
      if (v !== undefined) { saldoInicial = v; break; }
    }
  }

  // Receitas
  const vendaColeiras  = findRow('Venda de Coleiras');
  const assinaturas    = findRow('Assinaturas do Aplicativo');

  // Despesas
  const fabricacao     = findRow('Fabricação das Coleiras');
  const importacao     = findRow('Importação de Placas');
  const folha          = findRow('Folha de Pagamento');

  // CAPEX
  const equipamentos   = findRow('Equipamentos da Área');
  const estrutura      = findRow('Estrutura da Fábrica');
  const desenvolvimento= findRow('Desenvolvimento Tecnológico');
  const homologacoes   = findRow('Homologações');

  // Recalcular tudo em JS
  const totalEntradas  = vendaColeiras.map((v, i) => v + assinaturas[i]);
  const totalSaidas    = fabricacao.map((v, i) => v + importacao[i] + folha[i]);
  const totalInvest    = equipamentos.map((v, i) => v + estrutura[i] + desenvolvimento[i] + homologacoes[i]);
  const fluxoLiquido   = totalEntradas.map((v, i) => v - totalSaidas[i] - totalInvest[i]);

  // Saldo final acumulado
  const saldoFinal = [];
  let acc = saldoInicial;
  for (let m = 0; m < MONTHS; m++) {
    acc += fluxoLiquido[m];
    saldoFinal.push(acc);
  }

  // Saldo inicial de cada mês
  const saldoInicialMes = [saldoInicial];
  for (let m = 0; m < MONTHS - 1; m++) saldoInicialMes.push(saldoFinal[m]);

  return {
    saldoInicial,
    saldoInicialMes,
    vendaColeiras, assinaturas,
    fabricacao, importacao, folha,
    equipamentos, estrutura, desenvolvimento, homologacoes,
    totalEntradas, totalSaidas, totalInvest, fluxoLiquido, saldoFinal,
  };
}

/* ─── ESTADO / DADOS FILTRADOS ──────────────────────────── */
function getFilteredData(raw) {
  // Apenas Ano 1 existe; retorna todos os 12 meses
  return raw;
}

/* ─── UTILS DOM ─────────────────────────────────────────── */
const $ = id => document.getElementById(id);

function destroyChart(key) {
  if (CFG.chartInstances[key]) {
    CFG.chartInstances[key].destroy();
    delete CFG.chartInstances[key];
  }
}

function makeChart(key, ctx, config) {
  destroyChart(key);
  if (!ctx) return null;
  const inst = new Chart(ctx, config);
  CFG.chartInstances[key] = inst;
  return inst;
}

/* ─── ANIMAÇÃO DE CONTAGEM ──────────────────────────────── */
function animateCount(el, target, duration = 900) {
  if (!el) return;
  const start = performance.now();
  const from  = parseFloat(el.dataset.prev || 0) || 0;
  const step  = ts => {
    const p  = Math.min((ts - start) / duration, 1);
    const e  = 1 - Math.pow(1 - p, 3);
    const v  = from + (target - from) * e;
    el.dataset.prev = v;
    el.textContent = fmtBRL(v);
    if (p < 1) requestAnimationFrame(step);
    else { el.dataset.prev = target; el.textContent = fmtBRL(target); }
  };
  requestAnimationFrame(step);
}

/* ─── CRIAÇÃO DE KPI CARD ───────────────────────────────── */
function kpiCard({ icon, label, value, pct, sub, color = 'blue', badge = 'neutral' }) {
  const badgeClass = badge === 'pos' ? 'positive' : badge === 'neg' ? 'negative' : 'neutral';
  return `
    <div class="kpi-card">
      <div class="kpi-top">
        <div class="kpi-icon" style="background:rgba(${iconRGB(color)},0.15);color:${iconColor(color)}">
          <i class="${icon}"></i>
        </div>
        <span class="kpi-badge ${badgeClass}">${pct}</span>
      </div>
      <div class="kpi-value" data-prev="0">${fmtBRL(value)}</div>
      <div class="kpi-label">${label}</div>
      <div class="kpi-sub">${sub || ''}</div>
    </div>`;
}
function iconRGB(c) {
  const m = { blue:'37,99,235', green:'34,197,94', red:'239,68,68',
               yellow:'245,158,11', purple:'139,92,246', cyan:'6,182,212', orange:'249,115,22' };
  return m[c] || '37,99,235';
}
function iconColor(c) {
  const m = { blue:'#3B82F6', green:'#22C55E', red:'#EF4444',
               yellow:'#F59E0B', purple:'#8B5CF6', cyan:'#06B6D4', orange:'#F97316' };
  return m[c] || '#3B82F6';
}

/* ─── OPÇÕES PADRÃO DE GRÁFICO ──────────────────────────── */
function baseOpts(extra = {}) {
  return {
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: { labels: { color: '#94A3B8', font: { size: 11 }, boxWidth: 12, padding: 14 } },
      tooltip: {
        backgroundColor: '#1E293B',
        titleColor: '#F1F5F9',
        bodyColor: '#94A3B8',
        borderColor: 'rgba(255,255,255,0.1)',
        borderWidth: 1,
        callbacks: {
          label: ctx => {
            const v = ctx.parsed.y !== undefined ? ctx.parsed.y : ctx.parsed;
            return ` ${fmtBRL(typeof v === 'number' ? v : 0)}`;
          },
        },
      },
    },
    scales: {
      x: { ticks: { color: '#64748B', font: { size: 10 } }, grid: { color: 'rgba(255,255,255,0.04)' } },
      y: { ticks: { color: '#64748B', font: { size: 10 }, callback: v => fmtBRL(v) }, grid: { color: 'rgba(255,255,255,0.06)' } },
    },
    ...extra,
  };
}

function pieOpts() {
  return {
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: { position: 'bottom', labels: { color: '#94A3B8', font: { size: 11 }, boxWidth: 12, padding: 14 } },
      tooltip: {
        backgroundColor: '#1E293B',
        titleColor: '#F1F5F9',
        bodyColor: '#94A3B8',
        callbacks: {
          label: ctx => ` ${fmtBRL(ctx.parsed)} (${(ctx.parsed / ctx.dataset.data.reduce((a,b)=>a+b,0)*100).toFixed(1)}%)`,
        },
      },
    },
  };
}

/* ─── PERÍODO ───────────────────────────────────────────── */
function setPeriod(id, txt) {
  const el = $(id);
  if (el) el.textContent = txt;
}

/* ─── RENDER DASHBOARD ──────────────────────────────────── */
function renderDashboard(d) {
  const totalE = d.totalEntradas.reduce((a,b)=>a+b,0);
  const totalS = d.totalSaidas.reduce((a,b)=>a+b,0);
  const totalI = d.totalInvest.reduce((a,b)=>a+b,0);
  const fluxo  = totalE - totalS - totalI;
  const margem = totalE > 0 ? ((totalE - totalS) / totalE) * 100 : 0;

  setPeriod('dashPeriod', 'Ano 1 — Jan a Dez');

  // KPI Grid
  const grid = $('kpiGrid');
  if (grid) {
    grid.innerHTML = [
      kpiCard({ icon:'fas fa-wallet', label:'Saldo Inicial de Caixa', value: d.saldoInicial, pct: '—', sub:'Capital inicial aportado', color:'blue', badge:'neutral' }),
      kpiCard({ icon:'fas fa-arrow-trend-up', label:'Total de Entradas', value: totalE, pct: fmtPct(100), sub:'Receitas acumuladas no ano', color:'green', badge:'pos' }),
      kpiCard({ icon:'fas fa-arrow-trend-down', label:'Total de Saídas Operacionais', value: totalS, pct: fmtPct(-(totalS/totalE*100)), sub:'Despesas operacionais no ano', color:'red', badge:'neg' }),
      kpiCard({ icon:'fas fa-industry', label:'Total de Investimentos (CAPEX)', value: totalI, pct: fmtPct(-(totalI/totalE*100)), sub:'Investimentos estruturais', color:'yellow', badge:'neg' }),
      kpiCard({ icon:'fas fa-chart-line', label:'Fluxo Líquido', value: fluxo, pct: fmtPct(fluxo/totalE*100), sub:'Entradas − Saídas − Investimentos', color: fluxo>=0?'green':'red', badge: fluxo>=0?'pos':'neg' }),
      kpiCard({ icon:'fas fa-piggy-bank', label:'Saldo Final de Caixa', value: d.saldoFinal[11], pct: fmtPct((d.saldoFinal[11]-d.saldoInicial)/d.saldoInicial*100), sub:'Projetado ao final do Ano 1', color:'cyan', badge: d.saldoFinal[11]>=d.saldoInicial?'pos':'neg' }),
    ].join('');
    grid.querySelectorAll('.kpi-value').forEach(el => {
      const v = parseFloat(el.textContent.replace(/[^\d,-]/g,'').replace(',','.')) || 0;
      animateCount(el, parseFloat(el.textContent.replace(/[R$\s.]/g,'').replace(',','.')) || 0);
    });
  }

  // Entradas vs Saídas
  makeChart('chartEntradasSaidas', $('chartEntradasSaidas'), {
    type: 'bar',
    data: {
      labels: CFG.months,
      datasets: [
        { label: 'Entradas', data: d.totalEntradas, backgroundColor: 'rgba(34,197,94,0.75)', borderRadius: 4 },
        { label: 'Saídas Operacionais', data: d.totalSaidas, backgroundColor: 'rgba(239,68,68,0.75)', borderRadius: 4 },
        { label: 'Investimentos', data: d.totalInvest, backgroundColor: 'rgba(245,158,11,0.75)', borderRadius: 4 },
      ],
    },
    options: baseOpts(),
  });

  // Saldo Final
  makeChart('chartSaldoFinal', $('chartSaldoFinal'), {
    type: 'line',
    data: {
      labels: CFG.months,
      datasets: [{
        label: 'Saldo Final',
        data: d.saldoFinal,
        borderColor: '#3B82F6',
        backgroundColor: 'rgba(37,99,235,0.12)',
        fill: true,
        tension: 0.4,
        pointBackgroundColor: '#3B82F6',
        pointRadius: 4,
      }],
    },
    options: baseOpts(),
  });

  // Acumulado
  makeChart('chartAcumulado', $('chartAcumulado'), {
    type: 'line',
    data: {
      labels: CFG.months,
      datasets: [{
        label: 'Fluxo Acumulado',
        data: d.saldoFinal,
        borderColor: '#06B6D4',
        backgroundColor: 'rgba(6,182,212,0.12)',
        fill: true,
        tension: 0.4,
        pointBackgroundColor: '#06B6D4',
        pointRadius: 4,
      }],
    },
    options: baseOpts(),
  });

  // Receitas Pizza
  const totalVenda = d.vendaColeiras.reduce((a,b)=>a+b,0);
  const totalSaaS  = d.assinaturas.reduce((a,b)=>a+b,0);
  makeChart('chartReceitasPizza', $('chartReceitasPizza'), {
    type: 'doughnut',
    data: {
      labels: ['Venda de Coleiras','Assinaturas SaaS'],
      datasets: [{ data: [totalVenda, totalSaaS], backgroundColor: [CFG.colors.green, CFG.colors.cyan], hoverOffset: 8 }],
    },
    options: pieOpts(),
  });

  // Despesas Pizza
  const totalFab  = d.fabricacao.reduce((a,b)=>a+b,0);
  const totalImp  = d.importacao.reduce((a,b)=>a+b,0);
  const totalFolha= d.folha.reduce((a,b)=>a+b,0);
  makeChart('chartDespesasPizza', $('chartDespesasPizza'), {
    type: 'doughnut',
    data: {
      labels: ['Fabricação (CPV)','Importação China','Folha de Pagamento'],
      datasets: [{ data: [totalFab, totalImp, totalFolha], backgroundColor: [CFG.colors.red, CFG.colors.orange, CFG.colors.yellow], hoverOffset: 8 }],
    },
    options: pieOpts(),
  });
}

/* ─── RENDER FLUXO DE CAIXA ─────────────────────────────── */
function renderFluxo(d) {
  const totalE  = d.totalEntradas.reduce((a,b)=>a+b,0);
  const totalS  = d.totalSaidas.reduce((a,b)=>a+b,0);
  const totalI  = d.totalInvest.reduce((a,b)=>a+b,0);
  const fluxo   = totalE - totalS - totalI;

  setPeriod('fluxoPeriod', 'Ano 1 — Projeção 12 Meses');

  const grid = $('kpiFluxo');
  if (grid) {
    grid.innerHTML = [
      kpiCard({ icon:'fas fa-arrow-trend-up', label:'Total de Entradas', value: totalE, pct: '+100%', sub:'Receitas totais', color:'green', badge:'pos' }),
      kpiCard({ icon:'fas fa-arrow-trend-down', label:'Total de Saídas', value: totalS, pct: fmtPct(-(totalS/totalE*100)), sub:'Despesas operacionais', color:'red', badge:'neg' }),
      kpiCard({ icon:'fas fa-industry', label:'Total CAPEX', value: totalI, pct: fmtPct(-(totalI/totalE*100)), sub:'Investimentos estruturais', color:'yellow', badge:'neg' }),
      kpiCard({ icon:'fas fa-chart-line', label:'Fluxo Líquido', value: fluxo, pct: fmtPct(fluxo/totalE*100), sub:'Resultado final', color: fluxo>=0?'green':'red', badge: fluxo>=0?'pos':'neg' }),
    ].join('');
  }

  makeChart('chartFluxoBarras', $('chartFluxoBarras'), {
    type: 'bar',
    data: {
      labels: CFG.months,
      datasets: [
        { label: 'Entradas', data: d.totalEntradas, backgroundColor: 'rgba(34,197,94,0.75)', borderRadius: 4 },
        { label: 'Saídas', data: d.totalSaidas, backgroundColor: 'rgba(239,68,68,0.75)', borderRadius: 4 },
        { label: 'Investimentos', data: d.totalInvest, backgroundColor: 'rgba(245,158,11,0.75)', borderRadius: 4 },
      ],
    },
    options: baseOpts(),
  });

  makeChart('chartFluxoLiquido', $('chartFluxoLiquido'), {
    type: 'bar',
    data: {
      labels: CFG.months,
      datasets: [{
        label: 'Fluxo Líquido',
        data: d.fluxoLiquido,
        backgroundColor: d.fluxoLiquido.map(v => v >= 0 ? 'rgba(34,197,94,0.75)' : 'rgba(239,68,68,0.75)'),
        borderRadius: 4,
      }],
    },
    options: baseOpts(),
  });

  makeChart('chartFluxoArea', $('chartFluxoArea'), {
    type: 'line',
    data: {
      labels: CFG.months,
      datasets: [{
        label: 'Saldo Acumulado',
        data: d.saldoFinal,
        borderColor: '#06B6D4',
        backgroundColor: 'rgba(6,182,212,0.12)',
        fill: true,
        tension: 0.4,
        pointBackgroundColor: '#06B6D4',
        pointRadius: 4,
      }],
    },
    options: baseOpts(),
  });

  // Tabela de fluxo
  const tbl = $('fluxoTable');
  if (tbl) {
    let html = `<table class="data-table">
      <thead><tr>
        <th>Categoria</th>
        ${CFG.months.map(m=>`<th class="number">${m}</th>`).join('')}
        <th class="number">Total</th>
      </tr></thead><tbody>`;

    const rows = [
      { label: 'Saldo Inicial', vals: d.saldoInicialMes, cls: '' },
      { label: '(+) Venda de Coleiras', vals: d.vendaColeiras, cls: 'positive' },
      { label: '(+) Assinaturas SaaS', vals: d.assinaturas, cls: 'positive' },
      { label: '(=) Total Entradas', vals: d.totalEntradas, cls: 'total-row', isTot: true },
      { label: '(-) Fabricação (CPV)', vals: d.fabricacao, cls: 'negative' },
      { label: '(-) Importação China', vals: d.importacao, cls: 'negative' },
      { label: '(-) Folha de Pagamento', vals: d.folha, cls: 'negative' },
      { label: '(=) Total Saídas', vals: d.totalSaidas, cls: 'total-row', isTot: true },
      { label: '(-) Equipamentos', vals: d.equipamentos, cls: 'negative' },
      { label: '(-) Estrutura/Fábrica', vals: d.estrutura, cls: 'negative' },
      { label: '(-) Desenvolvimento Tec.', vals: d.desenvolvimento, cls: 'negative' },
      { label: '(-) Homologações', vals: d.homologacoes, cls: 'negative' },
      { label: '(=) Total CAPEX', vals: d.totalInvest, cls: 'total-row', isTot: true },
      { label: '(=) Fluxo Líquido', vals: d.fluxoLiquido, cls: 'total-row', isTot: true },
      { label: '(=) Saldo Final', vals: d.saldoFinal, cls: 'total-row', isTot: true },
    ];

    rows.forEach(r => {
      const tot = r.vals.reduce((a,b)=>a+b,0);
      const rowCls = r.isTot ? 'total-row' : '';
      html += `<tr class="${rowCls}"><td>${r.label}</td>`;
      r.vals.forEach(v => {
        const cls = r.cls === 'positive' ? 'number positive' : r.cls === 'negative' ? 'number negative' : 'number';
        html += `<td class="${cls}">${fmtBRL(v)}</td>`;
      });
      const totCls = r.cls === 'positive' ? 'number positive' : r.cls === 'negative' ? 'number negative' : 'number';
      html += `<td class="${totCls}">${fmtBRL(tot)}</td></tr>`;
    });

    html += '</tbody></table>';
    tbl.innerHTML = html;
  }
}

/* ─── RENDER CONTAS A RECEBER ───────────────────────────── */
function renderReceber(d) {
  const totalVenda = d.vendaColeiras.reduce((a,b)=>a+b,0);
  const totalSaaS  = d.assinaturas.reduce((a,b)=>a+b,0);
  const totalE     = totalVenda + totalSaaS;
  const crescMedio = (() => {
    const meses = d.assinaturas;
    const diffs = [];
    for (let i = 1; i < meses.length; i++) {
      if (meses[i-1] > 0) diffs.push((meses[i]-meses[i-1])/meses[i-1]*100);
    }
    return diffs.length ? diffs.reduce((a,b)=>a+b,0)/diffs.length : 0;
  })();

  setPeriod('receberPeriod', 'Ano 1 — Acumulado');

  const grid = $('kpiReceber');
  if (grid) {
    grid.innerHTML = [
      kpiCard({ icon:'fas fa-arrow-trend-up', label:'Total a Receber', value: totalE, pct: '+100%', sub:'Receita total do ano', color:'green', badge:'pos' }),
      kpiCard({ icon:'fas fa-tags', label:'Venda de Coleiras', value: totalVenda, pct: fmtPct(totalVenda/totalE*100), sub:`${(totalVenda/totalE*100).toFixed(1)}% do faturamento`, color:'blue', badge:'pos' }),
      kpiCard({ icon:'fas fa-mobile-alt', label:'Assinaturas SaaS', value: totalSaaS, pct: fmtPct(totalSaaS/totalE*100), sub:'Receita recorrente', color:'cyan', badge:'pos' }),
      kpiCard({ icon:'fas fa-chart-line', label:'Crescimento Médio SaaS', value: 0, pct: fmtPct(crescMedio), sub:'Crescimento mês a mês', color:'purple', badge:'pos' }),
    ].join('');
    $('kpiReceber').querySelectorAll('.kpi-value')[3].textContent = `${crescMedio.toFixed(1)}%`;
  }

  makeChart('chartReceberDonut', $('chartReceberDonut'), {
    type: 'doughnut',
    data: {
      labels: ['Venda de Coleiras','Assinaturas SaaS'],
      datasets: [{ data: [totalVenda, totalSaaS], backgroundColor: [CFG.colors.blue, CFG.colors.cyan], hoverOffset: 8 }],
    },
    options: pieOpts(),
  });

  makeChart('chartReceberEvolucao', $('chartReceberEvolucao'), {
    type: 'bar',
    data: {
      labels: CFG.months,
      datasets: [
        { label: 'Venda de Coleiras', data: d.vendaColeiras, backgroundColor: 'rgba(37,99,235,0.75)', borderRadius: 4 },
        { label: 'Assinaturas SaaS', data: d.assinaturas, backgroundColor: 'rgba(6,182,212,0.75)', borderRadius: 4 },
      ],
    },
    options: baseOpts(),
  });

  const tbl = $('receberTable');
  if (tbl) {
    let html = `<table class="data-table"><thead><tr>
      <th>Mês</th><th class="number">Venda Coleiras</th><th class="number">Assinaturas SaaS</th><th class="number">Total</th><th class="number">Part. Coleiras</th><th class="number">Part. SaaS</th>
    </tr></thead><tbody>`;
    CFG.months.forEach((m, i) => {
      const tot = d.vendaColeiras[i] + d.assinaturas[i];
      html += `<tr>
        <td>${m}</td>
        <td class="number positive">${fmtBRL(d.vendaColeiras[i])}</td>
        <td class="number positive">${fmtBRL(d.assinaturas[i])}</td>
        <td class="number">${fmtBRL(tot)}</td>
        <td class="number">${tot>0?(d.vendaColeiras[i]/tot*100).toFixed(1)+'%':'—'}</td>
        <td class="number">${tot>0?(d.assinaturas[i]/tot*100).toFixed(1)+'%':'—'}</td>
      </tr>`;
    });
    const totG = totalVenda + totalSaaS;
    html += `<tr class="total-row">
      <td>TOTAL</td>
      <td class="number positive">${fmtBRL(totalVenda)}</td>
      <td class="number positive">${fmtBRL(totalSaaS)}</td>
      <td class="number">${fmtBRL(totG)}</td>
      <td class="number">${(totalVenda/totG*100).toFixed(1)}%</td>
      <td class="number">${(totalSaaS/totG*100).toFixed(1)}%</td>
    </tr>`;
    html += '</tbody></table>';
    tbl.innerHTML = html;
  }
}

/* ─── RENDER CONTAS A PAGAR ─────────────────────────────── */
function renderPagar(d) {
  const totalFab   = d.fabricacao.reduce((a,b)=>a+b,0);
  const totalImp   = d.importacao.reduce((a,b)=>a+b,0);
  const totalFolha = d.folha.reduce((a,b)=>a+b,0);
  const totalS     = totalFab + totalImp + totalFolha;
  const totalE     = d.totalEntradas.reduce((a,b)=>a+b,0);

  setPeriod('pagarPeriod', 'Ano 1 — Acumulado');

  const grid = $('kpiPagar');
  if (grid) {
    grid.innerHTML = [
      kpiCard({ icon:'fas fa-arrow-trend-down', label:'Total a Pagar', value: totalS, pct: fmtPct(-(totalS/totalE*100)), sub:`${(totalS/totalE*100).toFixed(1)}% das receitas`, color:'red', badge:'neg' }),
      kpiCard({ icon:'fas fa-cogs', label:'Fabricação (CPV)', value: totalFab, pct: fmtPct(totalFab/totalS*100), sub:'Custo do produto vendido', color:'orange', badge:'neg' }),
      kpiCard({ icon:'fas fa-ship', label:'Importação China', value: totalImp, pct: fmtPct(totalImp/totalS*100), sub:'Placas eletrônicas', color:'yellow', badge:'neg' }),
      kpiCard({ icon:'fas fa-users', label:'Folha de Pagamento', value: totalFolha, pct: fmtPct(totalFolha/totalS*100), sub:'Pessoal e encargos', color:'purple', badge:'neg' }),
    ].join('');
  }

  makeChart('chartPagarPizza', $('chartPagarPizza'), {
    type: 'doughnut',
    data: {
      labels: ['Fabricação (CPV)','Importação China','Folha de Pagamento'],
      datasets: [{ data: [totalFab, totalImp, totalFolha], backgroundColor: [CFG.colors.red, CFG.colors.orange, CFG.colors.yellow], hoverOffset: 8 }],
    },
    options: pieOpts(),
  });

  makeChart('chartPagarBarras', $('chartPagarBarras'), {
    type: 'bar',
    data: {
      labels: CFG.months,
      datasets: [
        { label: 'Fabricação', data: d.fabricacao, backgroundColor: 'rgba(239,68,68,0.75)', borderRadius: 4 },
        { label: 'Importação', data: d.importacao, backgroundColor: 'rgba(249,115,22,0.75)', borderRadius: 4 },
        { label: 'Folha', data: d.folha, backgroundColor: 'rgba(245,158,11,0.75)', borderRadius: 4 },
      ],
    },
    options: baseOpts(),
  });

  const tbl = $('pagarTable');
  if (tbl) {
    const categorias = [
      { label: 'Fabricação das Coleiras (CPV)', total: totalFab },
      { label: 'Importação de Placas (China)', total: totalImp },
      { label: 'Folha de Pagamento (Pessoal)', total: totalFolha },
    ].sort((a,b) => b.total - a.total);

    let html = `<table class="data-table"><thead><tr>
      <th>#</th><th>Categoria</th><th class="number">Total Anual</th><th class="number">Part. %</th><th class="number">Impacto Caixa</th>
    </tr></thead><tbody>`;
    categorias.forEach((c, i) => {
      html += `<tr>
        <td>${i+1}</td>
        <td>${c.label}</td>
        <td class="number negative">${fmtBRL(c.total)}</td>
        <td class="number">${(c.total/totalS*100).toFixed(1)}%</td>
        <td class="number negative">−${fmtBRL(c.total)}</td>
      </tr>`;
    });
    html += `<tr class="total-row"><td></td><td>TOTAL</td><td class="number negative">${fmtBRL(totalS)}</td><td class="number">100%</td><td class="number negative">−${fmtBRL(totalS)}</td></tr>`;
    html += '</tbody></table>';
    tbl.innerHTML = html;
  }
}

/* ─── RENDER INVESTIMENTOS ──────────────────────────────── */
function renderInvestimentos(d) {
  const totEq  = d.equipamentos.reduce((a,b)=>a+b,0);
  const totEst = d.estrutura.reduce((a,b)=>a+b,0);
  const totDev = d.desenvolvimento.reduce((a,b)=>a+b,0);
  const totHom = d.homologacoes.reduce((a,b)=>a+b,0);
  const totalI = totEq + totEst + totDev + totHom;
  const totalE = d.totalEntradas.reduce((a,b)=>a+b,0);

  setPeriod('investPeriod', 'Ano 1 — CAPEX Estrutural');

  const grid = $('kpiInvest');
  if (grid) {
    grid.innerHTML = [
      kpiCard({ icon:'fas fa-industry', label:'Total CAPEX', value: totalI, pct: fmtPct(-(totalI/totalE*100)), sub:`${(totalI/totalE*100).toFixed(1)}% das receitas`, color:'yellow', badge:'neg' }),
      kpiCard({ icon:'fas fa-microchip', label:'Equipamentos', value: totEq, pct: fmtPct(totEq/totalI*100), sub:'Área de montagem', color:'blue', badge:'neutral' }),
      kpiCard({ icon:'fas fa-building', label:'Estrutura/Fábrica', value: totEst, pct: fmtPct(totEst/totalI*100), sub:'Infraestrutura física', color:'orange', badge:'neutral' }),
      kpiCard({ icon:'fas fa-laptop-code', label:'Desenvolvimento Tec.', value: totDev, pct: fmtPct(totDev/totalI*100), sub:'Software e tecnologia', color:'purple', badge:'neutral' }),
    ].join('');
  }

  makeChart('chartInvestDonut', $('chartInvestDonut'), {
    type: 'doughnut',
    data: {
      labels: ['Equipamentos','Estrutura/Fábrica','Desenvolvimento Tec.','Homologações'],
      datasets: [{ data: [totEq, totEst, totDev, totHom], backgroundColor: [CFG.colors.blue, CFG.colors.orange, CFG.colors.purple, CFG.colors.yellow], hoverOffset: 8 }],
    },
    options: pieOpts(),
  });

  makeChart('chartInvestBarras', $('chartInvestBarras'), {
    type: 'bar',
    data: {
      labels: CFG.months,
      datasets: [
        { label: 'Equipamentos', data: d.equipamentos, backgroundColor: 'rgba(37,99,235,0.75)', borderRadius: 4 },
        { label: 'Estrutura', data: d.estrutura, backgroundColor: 'rgba(249,115,22,0.75)', borderRadius: 4 },
        { label: 'Desenvolvimento', data: d.desenvolvimento, backgroundColor: 'rgba(139,92,246,0.75)', borderRadius: 4 },
        { label: 'Homologações', data: d.homologacoes, backgroundColor: 'rgba(245,158,11,0.75)', borderRadius: 4 },
      ],
    },
    options: baseOpts(),
  });

  const tbl = $('investTable');
  if (tbl) {
    const cats = [
      { label:'Equipamentos de Montagem', vals: d.equipamentos, tot: totEq },
      { label:'Estrutura da Fábrica', vals: d.estrutura, tot: totEst },
      { label:'Desenvolvimento Tecnológico', vals: d.desenvolvimento, tot: totDev },
      { label:'Homologações (ANATEL/INMETRO)', vals: d.homologacoes, tot: totHom },
    ];
    let html = `<table class="data-table"><thead><tr>
      <th>Categoria</th>
      ${CFG.months.map(m=>`<th class="number">${m}</th>`).join('')}
      <th class="number">Total</th><th class="number">Part. %</th>
    </tr></thead><tbody>`;
    cats.forEach(c => {
      html += `<tr><td>${c.label}</td>`;
      c.vals.forEach(v => { html += `<td class="number${v>0?' negative':''}">${v>0?fmtBRL(v):'—'}</td>`; });
      html += `<td class="number negative">${fmtBRL(c.tot)}</td><td class="number">${(c.tot/totalI*100).toFixed(1)}%</td></tr>`;
    });
    html += `<tr class="total-row"><td>TOTAL CAPEX</td>`;
    d.totalInvest.forEach(v => { html += `<td class="number negative">${v>0?fmtBRL(v):'—'}</td>`; });
    html += `<td class="number negative">${fmtBRL(totalI)}</td><td class="number">100%</td></tr>`;
    html += '</tbody></table>';
    tbl.innerHTML = html;
  }
}

/* ─── RENDER DEMONSTRATIVO ──────────────────────────────── */
function renderDemonstrativo(d) {
  const stored = (() => { try { return JSON.parse(localStorage.getItem('demoRows') || 'null'); } catch { return null; } })();
  const rows = stored || buildDemoRows(d);
  CFG.demoRows = rows;
  renderDemoTable(rows);
}

function buildDemoRows(d) {
  const rows = [];
  const add = (label, vals, tipo) => rows.push({ label, vals: [...vals], tipo });
  add('Saldo Inicial', d.saldoInicialMes, 'saldo');
  add('Venda de Coleiras', d.vendaColeiras, 'receita');
  add('Assinaturas SaaS', d.assinaturas, 'receita');
  add('TOTAL ENTRADAS', d.totalEntradas, 'total');
  add('Fabricação (CPV)', d.fabricacao, 'despesa');
  add('Importação China', d.importacao, 'despesa');
  add('Folha de Pagamento', d.folha, 'despesa');
  add('TOTAL SAÍDAS', d.totalSaidas, 'total');
  add('Equipamentos', d.equipamentos, 'invest');
  add('Estrutura/Fábrica', d.estrutura, 'invest');
  add('Desenvolvimento Tec.', d.desenvolvimento, 'invest');
  add('Homologações', d.homologacoes, 'invest');
  add('TOTAL CAPEX', d.totalInvest, 'total');
  add('FLUXO LÍQUIDO', d.fluxoLiquido, 'total');
  add('SALDO FINAL', d.saldoFinal, 'total');
  return rows;
}

function renderDemoTable(rows) {
  const tbl = $('demoTable');
  if (!tbl) return;
  let html = `<table class="data-table" id="demoTableEl"><thead><tr>
    <th>Categoria</th>
    ${CFG.months.map(m=>`<th class="number">${m}</th>`).join('')}
    <th class="number">Total</th>
    <th>Ações</th>
  </tr></thead><tbody>`;

  rows.forEach((r, ri) => {
    const isTot = r.tipo === 'total';
    const tot   = r.vals.reduce((a,b)=>a+b,0);
    const cls   = r.tipo === 'receita' ? 'positive' : r.tipo === 'despesa' || r.tipo === 'invest' ? 'negative' : '';
    html += `<tr class="${isTot?'total-row':''}">
      <td><div class="editable-cell"><input value="${r.label}" data-ri="${ri}" data-col="label"></div></td>`;
    r.vals.forEach((v, ci) => {
      html += `<td class="number editable-cell ${cls}"><input class="number" value="${v.toFixed(0)}" data-ri="${ri}" data-ci="${ci}"></td>`;
    });
    html += `<td class="number ${cls}">${fmtBRL(tot)}</td>
      <td><div class="row-actions">
        <button class="row-btn dup" title="Duplicar" onclick="dupRow(${ri})"><i class="fas fa-copy"></i></button>
        <button class="row-btn del" title="Excluir" onclick="delRow(${ri})"><i class="fas fa-trash"></i></button>
      </div></td>
    </tr>`;
  });

  html += '</tbody></table>';
  tbl.innerHTML = html;

  // Eventos de edição
  tbl.querySelectorAll('input').forEach(inp => {
    inp.addEventListener('change', () => {
      const ri = parseInt(inp.dataset.ri);
      const ci = inp.dataset.ci !== undefined ? parseInt(inp.dataset.ci) : null;
      if (ci !== null) {
        CFG.demoRows[ri].vals[ci] = parseFloat(inp.value) || 0;
      } else {
        CFG.demoRows[ri].label = inp.value;
      }
    });
  });
}

window.dupRow = ri => {
  const clone = JSON.parse(JSON.stringify(CFG.demoRows[ri]));
  clone.label = clone.label + ' (cópia)';
  CFG.demoRows.splice(ri + 1, 0, clone);
  renderDemoTable(CFG.demoRows);
};
window.delRow = ri => {
  CFG.demoRows.splice(ri, 1);
  renderDemoTable(CFG.demoRows);
};

/* ─── RENDER COMPARATIVO ────────────────────────────────── */
function renderComparativo(d) {
  const totalE = d.totalEntradas.reduce((a,b)=>a+b,0);
  const totalS = d.totalSaidas.reduce((a,b)=>a+b,0);
  const totalI = d.totalInvest.reduce((a,b)=>a+b,0);
  const fluxo  = totalE - totalS - totalI;

  const grid = $('kpiComparativo');
  if (grid) {
    const margem = totalE > 0 ? ((totalE - totalS) / totalE) * 100 : 0;
    grid.innerHTML = [
      kpiCard({ icon:'fas fa-arrow-trend-up', label:'Faturamento Anual', value: totalE, pct: '+100%', sub:'Total do Ano 1', color:'green', badge:'pos' }),
      kpiCard({ icon:'fas fa-arrow-trend-down', label:'Despesas Operacionais', value: totalS, pct: fmtPct(-(totalS/totalE*100)), sub:'% do faturamento', color:'red', badge:'neg' }),
      kpiCard({ icon:'fas fa-industry', label:'CAPEX Total', value: totalI, pct: fmtPct(-(totalI/totalE*100)), sub:'Investimentos estruturais', color:'yellow', badge:'neg' }),
      kpiCard({ icon:'fas fa-chart-line', label:'Margem Operacional', value: 0, pct: fmtPct(margem), sub:'Receitas − Despesas', color:'cyan', badge:'pos' }),
    ].join('');
    $('kpiComparativo').querySelectorAll('.kpi-value')[3].textContent = `${margem.toFixed(1)}%`;
  }

  // Gráfico por trimestres
  const Q = (arr, q) => arr.slice(q*3, q*3+3).reduce((a,b)=>a+b,0);
  const labels = ['T1','T2','T3','T4'];
  makeChart('chartComparativo', $('chartComparativo'), {
    type: 'bar',
    data: {
      labels,
      datasets: [
        { label: 'Receitas', data: labels.map((_,i)=>Q(d.totalEntradas,i)), backgroundColor: 'rgba(34,197,94,0.75)', borderRadius: 4 },
        { label: 'Despesas', data: labels.map((_,i)=>Q(d.totalSaidas,i)), backgroundColor: 'rgba(239,68,68,0.75)', borderRadius: 4 },
        { label: 'Investimentos', data: labels.map((_,i)=>Q(d.totalInvest,i)), backgroundColor: 'rgba(245,158,11,0.75)', borderRadius: 4 },
        { label: 'Fluxo Líquido', data: labels.map((_,i)=>Q(d.fluxoLiquido,i)), type: 'line', borderColor: '#06B6D4', backgroundColor: 'transparent', tension: 0.4, pointRadius: 5, pointBackgroundColor: '#06B6D4' },
      ],
    },
    options: baseOpts(),
  });
}

/* ─── RENDER INTELIGÊNCIA ───────────────────────────────── */
function renderInteligencia(d) {
  const container = $('insightsContainer');
  if (!container) return;

  const totalE    = d.totalEntradas.reduce((a,b)=>a+b,0);
  const totalS    = d.totalSaidas.reduce((a,b)=>a+b,0);
  const totalI    = d.totalInvest.reduce((a,b)=>a+b,0);
  const fluxo     = totalE - totalS - totalI;
  const mediaE    = totalE / 12;
  const mediaS    = totalS / 12;
  const maxE      = Math.max(...d.totalEntradas);
  const minE      = Math.min(...d.totalEntradas);
  const maxEMes   = CFG.months[d.totalEntradas.indexOf(maxE)];
  const minEMes   = CFG.months[d.totalEntradas.indexOf(minE)];
  const maxFL     = Math.max(...d.fluxoLiquido);
  const minFL     = Math.min(...d.fluxoLiquido);
  const maxFLMes  = CFG.months[d.fluxoLiquido.indexOf(maxFL)];
  const minFLMes  = CFG.months[d.fluxoLiquido.indexOf(minFL)];
  const crescCaixa= d.saldoInicial > 0 ? ((d.saldoFinal[11] - d.saldoInicial) / d.saldoInicial * 100) : 0;
  const saasShare = (d.assinaturas.reduce((a,b)=>a+b,0) / totalE * 100);
  const margem    = totalE > 0 ? ((totalE - totalS) / totalE * 100) : 0;

  const insightData = [
    { icon:'fas fa-trophy', color:'green', rgb:'34,197,94', title:'Maior Faturamento', value: fmtBRL(maxE), desc:`O mês de ${maxEMes} registrou o maior volume de receitas no ano, impulsionado pelo crescimento das assinaturas SaaS.` },
    { icon:'fas fa-chart-line', color:'cyan', rgb:'6,182,212', title:'Média Mensal de Receitas', value: fmtBRL(mediaE), desc:`A empresa manteve uma média de ${fmtBRL(mediaE)} em entradas mensais, demonstrando solidez operacional.` },
    { icon:'fas fa-exclamation-triangle', color:'red', rgb:'239,68,68', title:'Maior Despesa Mensal', value: fmtBRL(Math.max(...d.totalSaidas)), desc:`O mês de maior pressão operacional foi ${CFG.months[d.totalSaidas.indexOf(Math.max(...d.totalSaidas))]}, reflexo dos ciclos de importação trimestral.` },
    { icon:'fas fa-chart-bar', color:'blue', rgb:'37,99,235', title:'Média Mensal de Despesas', value: fmtBRL(mediaS), desc:`As despesas operacionais médias de ${fmtBRL(mediaS)}/mês representam ${(mediaS/mediaE*100).toFixed(1)}% das receitas médias.` },
    { icon:'fas fa-star', color:'yellow', rgb:'245,158,11', title:'Melhor Resultado Operacional', value: fmtBRL(maxFL), desc:`${maxFLMes} apresentou o melhor fluxo líquido do período, indicando eficiência operacional máxima.` },
    { icon:'fas fa-arrow-down', color:'orange', rgb:'249,115,22', title:'Pior Resultado Operacional', value: fmtBRL(minFL), desc:`${minFLMes} registrou o menor fluxo líquido, principalmente pelo desembolso de CAPEX concentrado no início do projeto.` },
    { icon:'fas fa-piggy-bank', color:'purple', rgb:'139,92,246', title:'Crescimento do Caixa', value: fmtPct(crescCaixa), desc:`O saldo de caixa cresceu ${fmtPct(crescCaixa)} ao longo do ano, partindo de ${fmtBRL(d.saldoInicial)} até ${fmtBRL(d.saldoFinal[11])}.` },
    { icon:'fas fa-mobile-alt', color:'cyan', rgb:'6,182,212', title:'Dependência SaaS', value: `${saasShare.toFixed(1)}%`, desc:`As assinaturas do aplicativo representam ${saasShare.toFixed(1)}% do faturamento, com crescimento sequencial acelerado de 100% ao mês.` },
    { icon:'fas fa-percentage', color:'green', rgb:'34,197,94', title:'Margem Operacional', value: `${margem.toFixed(1)}%`, desc:`A margem operacional de ${margem.toFixed(1)}% evidencia a robustez do modelo de negócio de fabricação + SaaS.` },
  ];

  container.innerHTML = insightData.map(ins => `
    <div class="insight-card">
      <div class="insight-icon" style="--ins-rgb:${ins.rgb};--ins-color:${iconColor(ins.color)}">
        <i class="${ins.icon}"></i>
      </div>
      <div class="insight-title">${ins.title}</div>
      <div class="insight-value">${ins.value}</div>
      <div class="insight-desc">${ins.desc}</div>
    </div>`).join('');

  // Resumo executivo
  const resumo = $('resumoExecutivo');
  if (resumo) {
    resumo.innerHTML = `
      <h3><i class="fas fa-file-contract"></i> Resumo Executivo — Ano 1</h3>
      <p>
        <strong>Faturamento Anual:</strong> O projeto Vet Campo projeta receita total de <strong>${fmtBRL(totalE)}</strong> no primeiro ano,
        composta por vendas físicas de coleiras inteligentes (${(100-saasShare).toFixed(1)}% da receita) e receita recorrente de assinaturas
        do aplicativo SaaS (${saasShare.toFixed(1)}% da receita). O modelo híbrido garante previsibilidade e escalabilidade progressiva.
      </p>
      <p>
        <strong>Despesas e Investimentos:</strong> As despesas operacionais totalizam <strong>${fmtBRL(totalS)}</strong>,
        representando ${(totalS/totalE*100).toFixed(1)}% das receitas. Os investimentos estruturais (CAPEX) somam <strong>${fmtBRL(totalI)}</strong>,
        concentrados no primeiro mês, cobrindo equipamentos, infraestrutura, desenvolvimento tecnológico e certificações.
      </p>
      <p>
        <strong>Resultado Financeiro:</strong> O fluxo líquido acumulado do período é de <strong>${fmtBRL(fluxo)}</strong>,
        com margem operacional de ${margem.toFixed(1)}%. O saldo final de caixa projetado alcança <strong>${fmtBRL(d.saldoFinal[11])}</strong>,
        representando crescimento de <strong>${fmtPct(crescCaixa)}</strong> em relação ao capital inicial de ${fmtBRL(d.saldoInicial)}.
      </p>
      <p>
        <strong>Tendência:</strong> A trajetória de crescimento é ascendente, sustentada pelo aumento mensal de 100% nas assinaturas SaaS —
        que passam de ${fmtBRL(d.assinaturas[0])} no mês 1 a ${fmtBRL(d.assinaturas[11])} no mês 12 — confirmando o potencial de
        escalabilidade e recorrência do modelo de negócio.
      </p>`;
  }
}

/* ─── YEAR TABS ─────────────────────────────────────────── */
function renderYearTabs() {
  const container = $('yearTabs');
  if (!container) return;
  container.innerHTML = `<button class="year-tab active" data-year="Ano 1">Ano 1</button>
    <button class="year-tab" data-year="T1">T1</button>
    <button class="year-tab" data-year="T2">T2</button>
    <button class="year-tab" data-year="T3">T3</button>
    <button class="year-tab" data-year="T4">T4</button>`;

  container.querySelectorAll('.year-tab').forEach(btn => {
    btn.addEventListener('click', () => {
      container.querySelectorAll('.year-tab').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      CFG.activeYear = btn.dataset.year;
      renderCurrentPage();
    });
  });
}

/* ─── DADOS FILTRADOS POR TRIMESTRE ─────────────────────── */
function applyFilter(raw) {
  const filterMap = { 'T1':[0,3], 'T2':[3,6], 'T3':[6,9], 'T4':[9,12], 'Ano 1':[0,12] };
  const [s, e] = filterMap[CFG.activeYear] || [0,12];

  const slice = arr => arr.slice(s, e);

  const vendaColeiras   = slice(raw.vendaColeiras);
  const assinaturas     = slice(raw.assinaturas);
  const fabricacao      = slice(raw.fabricacao);
  const importacao      = slice(raw.importacao);
  const folha           = slice(raw.folha);
  const equipamentos    = slice(raw.equipamentos);
  const estrutura       = slice(raw.estrutura);
  const desenvolvimento = slice(raw.desenvolvimento);
  const homologacoes    = slice(raw.homologacoes);
  const totalEntradas   = vendaColeiras.map((v,i) => v + assinaturas[i]);
  const totalSaidas     = fabricacao.map((v,i) => v + importacao[i] + folha[i]);
  const totalInvest     = equipamentos.map((v,i) => v + estrutura[i] + desenvolvimento[i] + homologacoes[i]);
  const fluxoLiquido    = totalEntradas.map((v,i) => v - totalSaidas[i] - totalInvest[i]);
  const saldoInicial    = s === 0 ? raw.saldoInicial : raw.saldoFinal[s-1];

  const saldoFinal = [];
  let acc = saldoInicial;
  for (let m = 0; m < totalEntradas.length; m++) { acc += fluxoLiquido[m]; saldoFinal.push(acc); }

  const saldoInicialMes = [saldoInicial];
  for (let m = 0; m < totalEntradas.length - 1; m++) saldoInicialMes.push(saldoFinal[m]);

  // Override CFG.months para o período
  CFG._filteredMonths = CFG.months.slice(s, e);

  return { saldoInicial, saldoInicialMes, vendaColeiras, assinaturas, fabricacao, importacao, folha,
    equipamentos, estrutura, desenvolvimento, homologacoes,
    totalEntradas, totalSaidas, totalInvest, fluxoLiquido, saldoFinal };
}

/* ─── NAVEGAÇÃO ENTRE PÁGINAS ───────────────────────────── */
function showPage(page) {
  document.querySelectorAll('.page').forEach(p => p.classList.add('hidden'));
  const el = $(`page-${page}`);
  if (el) el.classList.remove('hidden');

  document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active'));
  const navEl = document.querySelector(`.nav-item[data-page="${page}"]`);
  if (navEl) navEl.classList.add('active');

  CFG.activePage = page;
  renderCurrentPage();
}

function renderCurrentPage() {
  if (!CFG.rawData) return;
  const d = applyFilter(CFG.rawData);
  // Troca temporária dos meses para renderizar corretamente
  const origMonths = CFG.months;
  CFG.months = CFG._filteredMonths || CFG.months;

  const page = CFG.activePage;
  if (page === 'dashboard')    renderDashboard(d);
  else if (page === 'fluxo')   renderFluxo(d);
  else if (page === 'receber') renderReceber(d);
  else if (page === 'pagar')   renderPagar(d);
  else if (page === 'investimentos') renderInvestimentos(d);
  else if (page === 'demonstrativo') renderDemonstrativo(d);
  else if (page === 'comparativo')   renderComparativo(d);
  else if (page === 'inteligencia')  renderInteligencia(d);

  CFG.months = origMonths;
}

/* ─── CARREGAR PLANILHA ─────────────────────────────────── */
function loadFile(file) {
  if (!file) return;
  const reader = new FileReader();
  reader.onload = e => {
    try {
      CFG.rawData = parseWorkbook(e.target.result);
      CFG.localData = null;
      CFG.demoRows  = null;

      // Esconde loading, mostra dashboard
      const ls = $('loadingState');
      if (ls) ls.style.display = 'none';
      showPage('dashboard');

      // Atualiza UI
      const fn = $('configFileName');
      if (fn) fn.textContent = file.name;
      const lu = $('lastUpdated');
      if (lu) lu.innerHTML = `<i class="fas fa-clock"></i> ${new Date().toLocaleString('pt-BR')}`;
    } catch (err) {
      alert('Erro ao processar planilha: ' + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

/* ─── TEMA ──────────────────────────────────────────────── */
function setTheme(theme) {
  CFG.theme = theme;
  document.documentElement.setAttribute('data-theme', theme);
  localStorage.setItem('theme', theme);

  const icon = $('themeIcon');
  if (icon) { icon.className = theme === 'dark' ? 'fas fa-moon' : 'fas fa-sun'; }

  const d = $('themeDark'), l = $('themeLight');
  if (d && l) {
    d.classList.toggle('active', theme === 'dark');
    l.classList.toggle('active', theme === 'light');
  }

  // Atualiza gráficos
  Object.values(CFG.chartInstances).forEach(c => {
    if (c && c.update) c.update();
  });
}

/* ─── SIDEBAR TOGGLE ────────────────────────────────────── */
function toggleSidebar() {
  CFG.sidebarCollapsed = !CFG.sidebarCollapsed;
  const sidebar = $('sidebar');
  const wrapper = $('mainWrapper');
  const icon    = $('toggleIcon');
  if (sidebar) sidebar.classList.toggle('collapsed', CFG.sidebarCollapsed);
  if (wrapper) wrapper.classList.toggle('sidebar-sm', CFG.sidebarCollapsed);
  if (icon) icon.className = CFG.sidebarCollapsed ? 'fas fa-chevron-right' : 'fas fa-chevron-left';
}

/* ─── EXPORTAR PDF ──────────────────────────────────────── */
async function exportPDF() {
  if (!CFG.rawData) return alert('Carregue a planilha primeiro.');
  try {
    const { jsPDF } = window.jspdf;
    const canvas    = await html2canvas(document.getElementById('page-' + CFG.activePage), { scale: 1.5, backgroundColor: '#0F172A', useCORS: true });
    const imgData   = canvas.toDataURL('image/png');
    const pdf       = new jsPDF('l', 'mm', 'a4');
    const pW        = pdf.internal.pageSize.getWidth();
    const pH        = pdf.internal.pageSize.getHeight();
    const ratio     = Math.min(pW / canvas.width, pH / canvas.height) * 96;
    pdf.addImage(imgData, 'PNG', 0, 0, canvas.width * ratio, canvas.height * ratio);
    pdf.save('Vet_Campo_Dashboard.pdf');
  } catch (err) { alert('Erro ao exportar PDF: ' + err.message); }
}

/* ─── EXPORTAR EXCEL ────────────────────────────────────── */
function exportExcel() {
  if (!CFG.rawData) return alert('Carregue a planilha primeiro.');
  const d   = applyFilter(CFG.rawData);
  const wb  = XLSX.utils.book_new();

  const rows = [
    ['Categoria', ...CFG.months.slice(0, d.totalEntradas.length), 'Total'],
    ['Saldo Inicial', ...d.saldoInicialMes, d.saldoInicial],
    ['Venda de Coleiras', ...d.vendaColeiras, d.vendaColeiras.reduce((a,b)=>a+b,0)],
    ['Assinaturas SaaS', ...d.assinaturas, d.assinaturas.reduce((a,b)=>a+b,0)],
    ['TOTAL ENTRADAS', ...d.totalEntradas, d.totalEntradas.reduce((a,b)=>a+b,0)],
    ['Fabricação (CPV)', ...d.fabricacao, d.fabricacao.reduce((a,b)=>a+b,0)],
    ['Importação China', ...d.importacao, d.importacao.reduce((a,b)=>a+b,0)],
    ['Folha de Pagamento', ...d.folha, d.folha.reduce((a,b)=>a+b,0)],
    ['TOTAL SAÍDAS', ...d.totalSaidas, d.totalSaidas.reduce((a,b)=>a+b,0)],
    ['Equipamentos', ...d.equipamentos, d.equipamentos.reduce((a,b)=>a+b,0)],
    ['Estrutura/Fábrica', ...d.estrutura, d.estrutura.reduce((a,b)=>a+b,0)],
    ['Desenvolvimento', ...d.desenvolvimento, d.desenvolvimento.reduce((a,b)=>a+b,0)],
    ['Homologações', ...d.homologacoes, d.homologacoes.reduce((a,b)=>a+b,0)],
    ['TOTAL CAPEX', ...d.totalInvest, d.totalInvest.reduce((a,b)=>a+b,0)],
    ['FLUXO LÍQUIDO', ...d.fluxoLiquido, d.fluxoLiquido.reduce((a,b)=>a+b,0)],
    ['SALDO FINAL', ...d.saldoFinal, d.saldoFinal[d.saldoFinal.length-1]],
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, 'Fluxo de Caixa');
  XLSX.writeFile(wb, 'Vet_Campo_Financeiro.xlsx');
}

/* ─── IMPRIMIR ──────────────────────────────────────────── */
function printDashboard() {
  window.print();
}

/* ─── DRAG & DROP ───────────────────────────────────────── */
function setupDragDrop() {
  const la = document.querySelector('.upload-area');
  if (!la) return;
  la.addEventListener('dragover', e => { e.preventDefault(); la.style.borderColor = '#3B82F6'; });
  la.addEventListener('dragleave', () => { la.style.borderColor = ''; });
  la.addEventListener('drop', e => {
    e.preventDefault();
    la.style.borderColor = '';
    const file = e.dataTransfer.files[0];
    if (file) loadFile(file);
  });
}

/* ─── INIT ──────────────────────────────────────────────── */
function init() {
  // Tema salvo
  const savedTheme = localStorage.getItem('theme') || 'dark';
  setTheme(savedTheme);

  // Year tabs
  renderYearTabs();

  // Navegação sidebar
  document.querySelectorAll('.nav-item[data-page]').forEach(item => {
    item.addEventListener('click', e => {
      e.preventDefault();
      showPage(item.dataset.page);
    });
  });

  // Sidebar toggle
  const st = $('sidebarToggle');
  if (st) st.addEventListener('click', toggleSidebar);

  // Theme toggle
  const tt = $('themeToggle');
  if (tt) tt.addEventListener('click', () => setTheme(CFG.theme === 'dark' ? 'light' : 'dark'));

  const td = $('themeDark');
  if (td) td.addEventListener('click', () => setTheme('dark'));
  const tl = $('themeLight');
  if (tl) tl.addEventListener('click', () => setTheme('light'));

  // File inputs
  [$('fileInput'), $('fileInputMain'), $('fileInputConfig')].forEach(fi => {
    if (fi) fi.addEventListener('change', e => { if (e.target.files[0]) loadFile(e.target.files[0]); });
  });

  // Export / Print
  const ep = $('exportPDF');
  if (ep) ep.addEventListener('click', exportPDF);
  const ee = $('exportExcel');
  if (ee) ee.addEventListener('click', exportExcel);
  const pb = $('printBtn');
  if (pb) pb.addEventListener('click', printDashboard);

  // Demonstrativo buttons
  const ar = $('addRowBtn');
  if (ar) ar.addEventListener('click', () => {
    if (!CFG.demoRows) return;
    CFG.demoRows.push({ label: 'Nova Linha', vals: Array(12).fill(0), tipo: 'receita' });
    renderDemoTable(CFG.demoRows);
  });
  const sl = $('saveLocalBtn');
  if (sl) sl.addEventListener('click', () => {
    if (!CFG.demoRows) return;
    localStorage.setItem('demoRows', JSON.stringify(CFG.demoRows));
    sl.innerHTML = '<i class="fas fa-check"></i> Salvo!';
    setTimeout(() => { sl.innerHTML = '<i class="fas fa-save"></i> Salvar'; }, 2000);
  });
  const rl = $('resetLocalBtn');
  if (rl) rl.addEventListener('click', () => {
    localStorage.removeItem('demoRows');
    if (CFG.rawData) { CFG.demoRows = null; renderDemonstrativo(applyFilter(CFG.rawData)); }
  });

  // Drag & drop
  setupDragDrop();

  // lastUpdated inicial
  const lu = $('lastUpdated');
  if (lu) lu.innerHTML = `<i class="fas fa-clock"></i> Aguardando planilha…`;

  // Auto-load se quiser testar com arquivo padrão (opcional - descomentado se necessário)
  // fetch('Rotinas_Financeiras_Fluxo_Caixa.xlsx').then(r=>r.arrayBuffer()).then(ab=>{...})
}

document.addEventListener('DOMContentLoaded', init);
