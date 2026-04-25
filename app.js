const URL_KEY = 'gp_fornecedores_script_url';
const THEME_KEY = 'gp_dashboard_theme';
const AUTO_REFRESH_MS = 5 * 60 * 1000;
const DEFAULT_PAGE_SIZE = 15;

let autoRefreshEnabled = true;
let autoRefreshTimer = null;
let countdownTimer = null;
let nextRefreshAt = 0;

let allRows = [];
let filteredRows = [];
let currentPage = 1;
let pageSize = DEFAULT_PAGE_SIZE;

const APPS_SCRIPT_CODE = `function doGet(e) {
  try {
    var ss     = SpreadsheetApp.getActiveSpreadsheet();
    var sheet  = ss.getSheets()[0];
    var values = sheet.getDataRange().getValues();

    var headerIdx = -1;
    for (var i = 0; i < Math.min(values.length, 10); i++) {
      var row = values[i].join('').toLowerCase();
      if (row.indexOf('codigo') >= 0 || row.indexOf('código') >= 0 || row.indexOf('nome fornecedor') >= 0) {
        headerIdx = i; break;
      }
    }
    if (headerIdx < 0) return resp({ erro: 'Cabeçalho não encontrado' });

    var headers = values[headerIdx].map(function(h){ return String(h).toLowerCase().trim(); });
    function col(kws) {
      for (var k=0; k<kws.length; k++) {
        for (var j=0; j<headers.length; j++) {
          if (headers[j].indexOf(kws[k]) >= 0) return j;
        }
      }
      return -1;
    }
    var idx = {
      cod:    col(['código','codigo','cod']),
      nome:   col(['nome fornecedor','nome']),
      cnpj:   col(['cnpj','cpf']),
      uf:     col(['uf']),
      cidade: col(['cidade']),
      simples:col(['simples']),
      fed:    col(['cnd federal','federal']),
      est:    col(['cnd estadual','estadual']),
      obs:    col(['observ'])
    };

    var rows = [];
    for (var r = headerIdx + 1; r < values.length; r++) {
      var cod  = String(values[r][idx.cod]  || '').trim();
      var nome = String(values[r][idx.nome] || '').trim();
      if (!cod || !nome) continue;
      rows.push({
        cod:    cod,
        nome:   nome,
        cnpj:   String(values[r][idx.cnpj]    || '').trim(),
        uf:     String(values[r][idx.uf]      || '').trim().toUpperCase(),
        cidade: String(values[r][idx.cidade]  || '').trim(),
        simples:String(values[r][idx.simples] || '').trim(),
        fed:    String(values[r][idx.fed]     || '').trim(),
        est:    String(values[r][idx.est]     || '').trim(),
        obs:    String(values[r][idx.obs]     || '').trim()
      });
    }
    return resp({ ok: true, total: rows.length, rows: rows });
  } catch(e) { return resp({ erro: e.message }); }
}
function resp(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}`;

function startAutoRefresh() {
  clearTimeout(autoRefreshTimer);
  clearInterval(countdownTimer);
  nextRefreshAt = Date.now() + AUTO_REFRESH_MS;
  autoRefreshTimer = setTimeout(() => loadData(), AUTO_REFRESH_MS);
  countdownTimer = setInterval(tickCountdown, 1000);
  tickCountdown();
  document.getElementById('autoRefreshBar').style.display = 'flex';
  document.getElementById('autoRefreshToggle').textContent = 'Pausar';
}

function tickCountdown() {
  const rem = nextRefreshAt - Date.now();
  if (rem <= 0) {
    document.getElementById('nextRefreshText').textContent = 'Atualizando...';
    return;
  }
  const m = Math.floor(rem / 60000);
  const s = Math.floor((rem % 60000) / 1000);
  document.getElementById('nextRefreshText').textContent = `Próxima atualização: ${m}:${String(s).padStart(2, '0')}`;
}

function setTheme(theme) {
  const selectedTheme = theme === 'dark' ? 'dark' : 'light';
  document.body.setAttribute('data-theme', selectedTheme);
  localStorage.setItem(THEME_KEY, selectedTheme);
  const themeToggle = document.getElementById('themeToggle');
  if (themeToggle) {
    const themeText = selectedTheme === 'dark' ? 'Escuro' : 'Claro';
    themeToggle.setAttribute('aria-label', `Tema atual: ${themeText}. Clique para alternar.`);
    themeToggle.setAttribute('title', `Tema atual: ${themeText}`);
  }
}

function initTheme() {
  const savedTheme = localStorage.getItem(THEME_KEY) || 'light';
  setTheme(savedTheme);
}

function toggleTheme() {
  const currentTheme = document.body.getAttribute('data-theme') === 'dark' ? 'dark' : 'light';
  setTheme(currentTheme === 'dark' ? 'light' : 'dark');
}

function toggleAutoRefresh() {
  autoRefreshEnabled = !autoRefreshEnabled;
  if (autoRefreshEnabled) {
    startAutoRefresh();
  } else {
    clearTimeout(autoRefreshTimer);
    clearInterval(countdownTimer);
    document.getElementById('nextRefreshText').textContent = 'Auto-atualização pausada';
    document.getElementById('autoRefreshToggle').textContent = 'Retomar';
  }
}

function saveScriptUrl() {
  const url = document.getElementById('scriptUrlInput').value.trim();
  if (!url.startsWith('https://script.google.com')) {
    alert('URL inválida. Deve começar com https://script.google.com/macros/s/...');
    return;
  }
  localStorage.setItem(URL_KEY, url);
  document.getElementById('setupBanner').style.display = 'none';
  loadData();
}

function normFed(v) {
  const s = (v || '').toLowerCase();
  if (s.includes('irregular')) return 'Irregular';
  if (s.includes('positiva') || s.includes('efeito')) return 'Positiva c/ efeito neg.';
  if (s.includes('regular')) return 'Regular';
  return '';
}

function normEst(v) {
  const s = (v || '').toLowerCase();
  if (s.includes('irregular')) return 'Irregular';
  if (s.includes('regular')) return 'Regular';
  return '';
}

function normSimples(v) {
  const s = (v || '').toLowerCase().trim();
  if (s === 'sim') return 'Sim';
  if (s === 'não' || s === 'nao') return 'Não';
  return 'Sem info';
}

function bFed(v) {
  if (v === 'Irregular') return '<span class="badge badge-irr">Irregular</span>';
  if (v === 'Positiva c/ efeito neg.') return '<span class="badge badge-pos">Positiva c/ efeito</span>';
  if (v === 'Regular') return '<span class="badge badge-ok">Regular</span>';
  return '<span class="badge badge-blank">Sem info</span>';
}

function bEst(v) {
  if (v === 'Irregular') return '<span class="badge badge-irr">Irregular</span>';
  if (v === 'Regular') return '<span class="badge badge-ok">Regular</span>';
  return '<span class="badge badge-blank">Sem info</span>';
}

function bSim(v) {
  if (v === 'Sim') return '<span class="badge badge-sim">Sim</span>';
  if (v === 'Não') return '<span class="badge badge-blank">Não</span>';
  return '<span class="badge badge-blank">Sem info</span>';
}

function renderBars(id, entries, maxN, colorFn) {
  document.getElementById(id).innerHTML = entries.slice(0, 7).map(([label, n]) => `
    <div class="bar-row">
      <div class="bar-label">${label}</div>
      <div class="bar-track"><div class="bar-fill" style="width:${Math.round((n / maxN) * 100)}%;background:${colorFn(label)};"></div></div>
      <div class="bar-count">${n}</div>
    </div>`).join('');
}

function makeDonut(id, labels, data, colors) {
  const canvas = document.getElementById(id);
  const ex = Chart.getChart(canvas);
  if (ex) ex.destroy();
  return new Chart(canvas, {
    type: 'doughnut',
    data: { labels, datasets: [{ data, backgroundColor: colors, borderWidth: 2, borderColor: '#fff', hoverOffset: 6 }] },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: '68%',
      plugins: {
        legend: { display: false },
        tooltip: { callbacks: { label: (ctx) => ` ${ctx.label}: ${ctx.raw}` } }
      }
    }
  });
}

function makeLegend(id, labels, data, colors) {
  document.getElementById(id).innerHTML = labels.map((l, i) =>
    `<div class="legend-item"><span class="legend-dot" style="background:${colors[i]}"></span>${l} &nbsp;${data[i]}</div>`
  ).join('');
}

function filterTable(resetPage = true) {
  const q = document.getElementById('searchInput').value.toLowerCase();
  const fFed = document.getElementById('filterFed').value;
  const fEst = document.getElementById('filterEst').value;
  const fSim = document.getElementById('filterSimples').value;

  filteredRows = allRows.filter((r) => {
    const text = [r.cod, r.nome, r.cnpj, r.uf, r.cidade, r.obs].join(' ').toLowerCase();
    if (q && !text.includes(q)) return false;
    if (fFed) {
      if (fFed === '__SEM_INFO__' && r.fed !== '') return false;
      if (fFed !== '__SEM_INFO__' && !r.fed.includes(fFed)) return false;
    }
    if (fEst) {
      if (fEst === '__SEM_INFO__' && r.est !== '') return false;
      if (fEst !== '__SEM_INFO__' && !r.est.includes(fEst)) return false;
    }
    if (fSim && r.simples !== fSim) return false;
    return true;
  });

  if (resetPage) currentPage = 1;
  renderPaginatedTable();
}

function renderPaginatedTable() {
  const total = filteredRows.length;
  const totalPages = Math.max(1, Math.ceil(total / pageSize));
  if (currentPage > totalPages) currentPage = totalPages;

  const start = (currentPage - 1) * pageSize;
  const end = start + pageSize;
  const rowsPage = filteredRows.slice(start, end);

  renderTable(rowsPage);
  updatePagination(totalPages, total, start, end);
}

function updatePagination(totalPages, total, start, end) {
  const info = document.getElementById('paginationInfo');
  const from = total === 0 ? 0 : start + 1;
  const to = Math.min(end, total);
  info.textContent = `Página ${currentPage} de ${totalPages} · mostrando ${from}-${to} de ${total}`;

  document.getElementById('prevPageBtn').disabled = currentPage <= 1;
  document.getElementById('nextPageBtn').disabled = currentPage >= totalPages;
  document.getElementById('pageJumpInput').value = currentPage;

  document.getElementById('tableMeta').textContent = `Exibindo ${total} de ${allRows.length} fornecedores`;
}

function prevPage() {
  if (currentPage <= 1) return;
  currentPage -= 1;
  renderPaginatedTable();
}

function nextPage() {
  const totalPages = Math.max(1, Math.ceil(filteredRows.length / pageSize));
  if (currentPage >= totalPages) return;
  currentPage += 1;
  renderPaginatedTable();
}

function setPageSize(value) {
  const parsed = Number(value);
  if (!Number.isFinite(parsed) || parsed <= 0) return;
  pageSize = parsed;
  currentPage = 1;
  renderPaginatedTable();
}

function goToPage() {
  const input = document.getElementById('pageJumpInput');
  const requested = Number(input.value);
  const totalPages = Math.max(1, Math.ceil(filteredRows.length / pageSize));
  if (!Number.isFinite(requested)) {
    input.value = currentPage;
    return;
  }
  currentPage = Math.min(totalPages, Math.max(1, Math.floor(requested)));
  renderPaginatedTable();
}

function getActiveFiltersSummary() {
  const filters = [];
  const q = document.getElementById('searchInput').value.trim();
  const fFed = document.getElementById('filterFed').value;
  const fEst = document.getElementById('filterEst').value;
  const fSim = document.getElementById('filterSimples').value;

  if (q) filters.push(`Busca: "${q}"`);
  if (fFed) filters.push(`CND Federal: ${fFed === '__SEM_INFO__' ? 'Sem informação' : fFed}`);
  if (fEst) filters.push(`CND Estadual: ${fEst === '__SEM_INFO__' ? 'Sem informação' : fEst}`);
  if (fSim) filters.push(`Simples: ${fSim}`);

  return filters.length > 0 ? filters.join(' | ') : 'Nenhum (visão completa)';
}

function renderTable(rows) {
  document.getElementById('tableBody').innerHTML = rows.length === 0
    ? '<tr><td colspan="9" style="text-align:center;color:var(--text-3);padding:1.5rem;">Nenhum resultado encontrado</td></tr>'
    : rows.map((r) => `
        <tr>
          <td style="font-weight:600;color:var(--text);font-family:'DM Serif Display',serif;">${r.cod}</td>
          <td style="font-size:11.5px;max-width:180px;">${r.nome}</td>
          <td style="font-size:11px;color:var(--text-3);font-family:monospace;">${r.cnpj}</td>
          <td>${r.uf}</td>
          <td>${r.cidade}</td>
          <td>${bFed(r.fed)}</td>
          <td>${bEst(r.est)}</td>
          <td>${bSim(r.simples)}</td>
          <td style="font-size:11px;color:var(--text-3);max-width:140px;">${r.obs || '–'}</td>
        </tr>`).join('');
}

function csvEscape(value) {
  const normalized = String(value ?? '').replace(/"/g, '""');
  return `"${normalized}"`;
}

function exportFilteredCsv() {
  if (filteredRows.length === 0) {
    alert('Não há dados filtrados para exportar.');
    return;
  }
  const headers = ['Codigo', 'Fornecedor', 'CNPJ_CPF', 'UF', 'Cidade', 'CND_Federal', 'CND_Estadual', 'Simples', 'Observacoes'];
  const lines = [headers.map(csvEscape).join(',')];
  filteredRows.forEach((r) => {
    lines.push([
      r.cod, r.nome, r.cnpj, r.uf, r.cidade,
      r.fed || 'Sem info', r.est || 'Sem info', r.simples, r.obs || ''
    ].map(csvEscape).join(','));
  });
  const blob = new Blob(['\uFEFF' + lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `fornecedores_filtrados_${new Date().toISOString().slice(0, 10)}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function exportFilteredPdf() {
  if (filteredRows.length === 0) {
    alert('Não há dados filtrados para exportar.');
    return;
  }
  if (!window.jspdf || !window.jspdf.jsPDF) {
    alert('Biblioteca de PDF não carregada.');
    return;
  }

  const doc = new window.jspdf.jsPDF({ orientation: 'landscape' });
  doc.setFontSize(12);
  doc.text('Fornecedores - visao filtrada', 14, 14);
  doc.setFontSize(9);
  doc.text(`Gerado em ${new Date().toLocaleString('pt-BR')}`, 14, 20);
  doc.text(`Filtros ativos: ${getActiveFiltersSummary()}`, 14, 26);

  const body = filteredRows.map((r) => [
    r.cod,
    r.nome,
    r.cnpj,
    r.uf,
    r.cidade,
    r.fed || 'Sem info',
    r.est || 'Sem info',
    r.simples,
    r.obs || ''
  ]);

  doc.autoTable({
    startY: 30,
    head: [['Codigo', 'Fornecedor', 'CNPJ/CPF', 'UF', 'Cidade', 'CND Federal', 'CND Estadual', 'Simples', 'Obs.']],
    body,
    styles: { fontSize: 7, cellPadding: 1.5 },
    headStyles: { fillColor: [26, 58, 107] }
  });

  doc.save(`fornecedores_filtrados_${new Date().toISOString().slice(0, 10)}.pdf`);
}

async function loadData() {
  const scriptUrl = localStorage.getItem(URL_KEY);

  if (!scriptUrl) {
    document.getElementById('setupBanner').style.display = 'block';
    document.getElementById('loading').style.display = 'none';
    document.getElementById('dashboard').style.display = 'none';
    document.getElementById('statusText').textContent = 'Aguardando configuração';
    document.getElementById('statusBadge').className = 'status-badge status-error';
    return;
  }

  document.getElementById('loading').style.display = 'block';
  document.getElementById('dashboard').style.display = 'none';
  document.getElementById('statusText').textContent = 'Carregando...';
  document.getElementById('statusBadge').className = 'status-badge status-live';

  let data;
  try {
    const res = await fetch(scriptUrl, { cache: 'no-store' });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    data = await res.json();
    if (data.erro) throw new Error(data.erro);
    if (!data.rows || data.rows.length === 0) throw new Error('Sem dados retornados');
  } catch (err) {
    document.getElementById('loading').style.display = 'none';
    document.getElementById('statusText').textContent = '✗ Erro na conexão';
    document.getElementById('statusBadge').className = 'status-badge status-error';
    document.getElementById('setupBanner').style.display = 'block';
    document.getElementById('scriptUrlInput').value = scriptUrl;
    console.error(err);
    return;
  }

  allRows = data.rows.map((r) => ({
    ...r,
    fed: normFed(r.fed),
    est: normEst(r.est),
    simples: normSimples(r.simples)
  }));

  renderDashboard(allRows);
  filteredRows = [...allRows];
  currentPage = 1;
  pageSize = Number(document.getElementById('pageSizeSelect')?.value || DEFAULT_PAGE_SIZE);
  renderPaginatedTable();

  document.getElementById('loading').style.display = 'none';
  document.getElementById('dashboard').style.display = 'block';
  document.getElementById('setupBanner').style.display = 'none';
  document.getElementById('statusText').textContent = '✓ Dados atualizados';
  document.getElementById('statusBadge').className = 'status-badge status-live';
  const now = new Date().toLocaleString('pt-BR');
  document.getElementById('lastUpdate').textContent = 'Última atualização: ' + now;
  document.getElementById('footerTime').textContent = 'Carregado em ' + now;
  if (autoRefreshEnabled) startAutoRefresh();
}

function renderDashboard(rows) {
  const total = rows.length;
  const fedC = { 'Regular': 0, 'Positiva c/ efeito neg.': 0, 'Irregular': 0, '': 0 };
  const estC = { 'Regular': 0, 'Irregular': 0, '': 0 };
  const simC = { 'Sim': 0, 'Não': 0, 'Sem info': 0 };
  const ufMap = {};
  const cityMap = {};

  rows.forEach((r) => {
    fedC[r.fed] = (fedC[r.fed] || 0) + 1;
    estC[r.est] = (estC[r.est] || 0) + 1;
    simC[r.simples] = (simC[r.simples] || 0) + 1;
    if (r.uf) ufMap[r.uf] = (ufMap[r.uf] || 0) + 1;
    if (r.cidade) cityMap[r.cidade] = (cityMap[r.cidade] || 0) + 1;
  });

  const ufS = Object.entries(ufMap).sort((a, b) => b[1] - a[1]);
  const cityS = Object.entries(cityMap).sort((a, b) => b[1] - a[1]);

  const fedOk = (fedC['Regular'] || 0) + (fedC['Positiva c/ efeito neg.'] || 0);
  const estOk = estC['Regular'] || 0;
  const irr = rows.filter((r) => r.fed === 'Irregular' || r.est === 'Irregular').length;

  document.getElementById('kpiTotal').textContent = total;
  document.getElementById('kpiFedOk').textContent = total > 0 ? Math.round((fedOk / total) * 100) + '%' : '–';
  document.getElementById('kpiFedSub').textContent = `${fedOk} de ${total} fornecedores`;
  document.getElementById('kpiEstOk').textContent = total > 0 ? Math.round((estOk / total) * 100) + '%' : '–';
  document.getElementById('kpiEstSub').textContent = `${estOk} de ${total}`;
  document.getElementById('kpiIrr').textContent = irr;
  document.getElementById('kpiSimples').textContent = total > 0 ? Math.round(((simC['Sim'] || 0) / total) * 100) + '%' : '–';
  document.getElementById('kpiSimplesSub').textContent = `${simC['Sim'] || 0} optantes`;

  const ufColors = ['#1A4A8A', '#3A6AAA', '#5A8ACA', '#7AAAEA', '#9ACAEA', '#BAEAFF', '#90B8E8'];
  const cityColors = ['#534AB7', '#7F77DD', '#AFA9EC', '#CECBF6', '#D3D1C7', '#B4B2A9', '#9A9890'];

  renderBars('ufBars', ufS, ufS[0]?.[1] || 1, (u) => ufColors[ufS.findIndex((x) => x[0] === u)] || '#90B8E8');
  renderBars('cityBars', cityS, cityS[0]?.[1] || 1, (c) => cityColors[cityS.findIndex((x) => x[0] === c)] || '#B4B2A9');

  makeDonut('chartFed', ['Regular', 'Positiva c/ efeito neg.', 'Irregular', 'Sem info'], [fedC['Regular'] || 0, fedC['Positiva c/ efeito neg.'] || 0, fedC['Irregular'] || 0, fedC[''] || 0], ['#1A3A6B', '#4A90D9', '#C0392B', '#B4B2A9']);
  makeLegend('legendFed', ['Regular', 'Positiva c/ efeito neg.', 'Irregular', 'Sem info'], [fedC['Regular'] || 0, fedC['Positiva c/ efeito neg.'] || 0, fedC['Irregular'] || 0, fedC[''] || 0], ['#1A3A6B', '#4A90D9', '#C0392B', '#B4B2A9']);

  makeDonut('chartEst', ['Regular', 'Irregular', 'Sem info'], [estC['Regular'] || 0, estC['Irregular'] || 0, estC[''] || 0], ['#1A4A8A', '#C0392B', '#B4B2A9']);
  makeLegend('legendEst', ['Regular', 'Irregular', 'Sem info'], [estC['Regular'] || 0, estC['Irregular'] || 0, estC[''] || 0], ['#1A4A8A', '#C0392B', '#B4B2A9']);

  makeDonut('chartSimples', ['Não', 'Sim', 'Sem info'], [simC['Não'] || 0, simC['Sim'] || 0, simC['Sem info'] || 0], ['#B87514', '#EF9F27', '#B4B2A9']);
  makeLegend('legendSimples', ['Não', 'Sim', 'Sem info'], [simC['Não'] || 0, simC['Sim'] || 0, simC['Sem info'] || 0], ['#B87514', '#EF9F27', '#B4B2A9']);

  const alerts = [];
  if (fedC['Irregular'] > 0) alerts.push({ cls: 'alert-red', icon: '⚠', txt: `<strong>${fedC['Irregular']} fornecedores com CND Federal Irregular</strong> — risco de retenção e responsabilidade solidária no IBS/CBS.` });
  if (estC['Irregular'] > 0) alerts.push({ cls: 'alert-amber', icon: '⚠', txt: `<strong>${estC['Irregular']} fornecedores com CND Estadual Irregular</strong> — impacta aproveitamento de créditos de ICMS e IBS na transição 2026–2033.` });
  if ((fedC[''] || 0) > 0) alerts.push({ cls: 'alert-blue', icon: 'ℹ', txt: `<strong>${fedC[''] || 0} registros sem CND</strong> — verifique se são pessoas físicas (CPF) ou entidades isentas. Classificar corretamente no cadastro.` });
  if (alerts.length === 0) alerts.push({ cls: 'alert-green', icon: '✓', txt: '<strong>Nenhuma pendência crítica</strong> — todos os fornecedores com CND verificada estão regulares.' });
  alerts.push({ cls: 'alert-green', icon: '✓', txt: `<strong>${simC['Sim'] || 0} optantes pelo Simples Nacional</strong> — monitorar escolha de recolhimento de IBS/CBS dentro ou fora do DAS (LC 214/2025).` });
  document.getElementById('alertList').innerHTML = alerts.map((a) => `<div class="alert ${a.cls}"><span class="alert-icon">${a.icon}</span><span>${a.txt}</span></div>`).join('');
}

window.toggleAutoRefresh = toggleAutoRefresh;
window.saveScriptUrl = saveScriptUrl;
window.loadData = loadData;
window.filterTable = () => filterTable(true);
window.prevPage = prevPage;
window.nextPage = nextPage;
window.setPageSize = setPageSize;
window.goToPage = goToPage;
window.exportFilteredCsv = exportFilteredCsv;
window.exportFilteredPdf = exportFilteredPdf;
window.setTheme = setTheme;
window.toggleTheme = toggleTheme;

document.getElementById('scriptCode').textContent = APPS_SCRIPT_CODE;
initTheme();
document.getElementById('loading').style.display = 'block';
loadData();
